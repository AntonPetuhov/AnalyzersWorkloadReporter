using Microsoft.Data.SqlClient;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;
using static System.Runtime.InteropServices.JavaScript.JSType;

namespace AnalyzersWorkloadReporter
{
    public class Reporter
    {
        // КДЛ
        string user = "mielogrammauser";
        string password = "Qw123456";
        // БАК
        string userBak = "ReportUser";
        string passwordBak = "RepUsr123";

        static DateTime validateDateFrom;
        static DateTime validateDateTo;

        Logger reportlogger = new Logger(AppDomain.CurrentDomain.BaseDirectory); // логгер 
        private readonly MailSender mailSender;

        private const string ReportKey = "AnalyzersWorkload";
        private readonly ReportMailSettings settings;
        //string[] emailsTo = { "anton.petuhov@dgoi.ru", "anna.mininkova@dgoi.ru" }; // кому отправляем отчет
        string[] emailsTo = { "anton.petuhov@dgoi.ru" }; // кому отправляем отчет
        private const string send_mail_subj = "Отчет по нагрузке анализаторов";
        private const string send_mail_text = "Отчет по нагрузке лабораторных анализаторов";

        // для перезапуска отчета в случае исключения
        private const int MaxRetryAttempts = 3; // колво попыток перезапуска
        private static readonly TimeSpan RetryDelay = TimeSpan.FromMinutes(5); // перезапуск через 5 мин

        public Reporter()
        {
            this.settings = new ReportMailSettings();
            mailSender = new MailSender(reportlogger);
        }

        // Определение типов анализаторов и их цветов
        private readonly Dictionary<string, (string Type, Color Color)> analyzerRules = new()
        {
            { "ACLTOP",     ("Коагулология",Color.LightGreen) },
            { "ACLTP300",   ("Коагулология",Color.LightGreen) },
            { "ACLTP30",    ("Коагулология",Color.LightGreen) },
            { "ACL750",     ("Коагулология",Color.LightGreen) },
            { "TEG",        ("Коагулология",Color.LightGreen) },
            { "TROMBD",     ("Коагулология",Color.LightGreen) },
            { "SYS2000",    ("Коагулология",Color.LightGreen) },
            { "ABL800_1",   ("КЩС, электролиты",Color.LightSeaGreen) },
            { "ABL800_2",   ("КЩС, электролиты",Color.LightSeaGreen) },
            { "ABL800_3",   ("КЩС, электролиты",Color.LightSeaGreen) },
            { "ABL8001",    ("КЩС, электролиты",Color.LightSeaGreen) },
            { "ABL8002",    ("КЩС, электролиты",Color.LightSeaGreen) },
            { "ABL8003",    ("КЩС, электролиты",Color.LightSeaGreen) },
            { "EXIAS",      ("КЩС, электролиты",Color.LightSeaGreen) },
            { "EXIASRP",    ("КЩС, электролиты",Color.LightSeaGreen) },
            { "ALINITC",    ("Биохимия",Color.LightBlue) },
            { "COB311",     ("Биохимия",Color.LightBlue) },
            { "MINBS620",   ("Биохимия",Color.LightBlue) },
            { "A4000",      ("Биохимия",Color.LightBlue) },
            { "CAPIL2",     ("Биохимия",Color.LightBlue) },
            { "SAPPHIRE",   ("Биохимия",Color.LightBlue) },
            { "MINICAP",    ("Биохимия",Color.LightBlue) },
            { "ALINITY",    ("Иммунология",Color.Orange) },
            { "ARI2000",    ("Иммунология",Color.Orange) },
            { "BNPROSP",    ("Иммунология",Color.Orange) },
            { "COBE411",    ("Иммунология",Color.Orange) },
            { "ARCHT",      ("Иммунология",Color.Orange) },
            { "ARCH2",      ("Иммунология",Color.Orange) },
            { "VIDAS",      ("Иммунология",Color.Orange) },
            { "ORTHO",      ("Группы крови",Color.LightCoral) },
            { "ORTHOVSN",   ("Группы крови",Color.LightCoral) },
            { "GALILEON",   ("Группы крови",Color.LightCoral) },
            { "MIN6200",    ("Гематология",Color.LightSalmon) },
            { "SYS1000",    ("Гематология",Color.LightSalmon) },
            { "XN10002",    ("Гематология",Color.LightSalmon) },
            { "SYXN550",    ("Гематология",Color.LightSalmon) },
            { "SYSKX21N",   ("Гематология",Color.LightSalmon) },
            { "SYXP300",    ("Гематология",Color.LightSalmon) },
            { "COBU601",    ("Анализаторы мочи",Color.LightYellow) },
            { "COBU701",    ("Анализаторы мочи",Color.LightYellow) },
            { "COB411",     ("Анализаторы мочи",Color.LightYellow) }

        };

        // Порядок типов при сортировке
        private readonly List<string> typeOrder = new()
        {
            "Коагулология",
            "КЩС, электролиты",
            "Биохимия",
            "Иммунология",
            "Группы крови",
            "Гематология",
            "Анализаторы мочи",
            "Прочие"
        };

        // полное название анализатора по коду
        private string GetAnalyzerFullName (string analyzer_code)
        {
            switch (analyzer_code)
            {
                case "ACLTOP":
                    return "ACL TOP 700";
                case "ACLTP300":
                    return "ACL TOP 300";
                case "ACLTP30":
                    return "ACL TOP 300";
                case "ACL750":
                    return "ACL TOP 750";
                case "ALINITC":
                    return "Alinity c";
                case "COB311":
                    return "Cobas c311";
                case "MINBS620":
                    return "Mindray BS620";
                case "A4000":
                    return "Architect c4000";
                case "CAPIL2":
                    return "Capillarys 2";
                case "SAPPHIRE":
                    return "SAPPHIRE 400";
                case "ALINITY":
                    return "Alinity i";
                case "ARI2000":
                    return "Architect i2000";
                case "BNPROSP":
                    return "NEPH 630";
                case "COBE411":
                    return "Cobas e411";
                case "ARCHT":
                    return "Architect (БАК лаб)";
                case "ARCH2":
                    return "Architect(2) (БАК лаб)";
                case "ORTHO":
                    return "Ortho Autovue";
                case "ORTHOVSN":
                    return "Ortho Vision";
                case "GALILEON":
                    return "NEO Immucor";
                case "MIN6200":
                    return "MINDRAY BC-6200";
                case "SYS1000":
                    return "Sysmex XN-1000";
                case "XN10002":
                    return "Sysmex XN-1000 (2)";
                case "SYXN550":
                    return "Sysmex XN-550";
                case "SYSKX21N":
                    return "Sysmex KX-21n";
                case "SYXP300":
                    return "Sysmex XP-300";
                case "COBU601":
                    return "Cobas u601";
                case "COBU701":
                    return "Cobas u701";
                case "COB411":
                    return "Cobas u411";
                case "TEG":
                    return "TEG 5000";
                case "VIDAS":
                    return "Mini Vidas";
                case "TROMBD":
                    return "Trombodynamics System";
                case "ABL800_1":
                    return "ABL 800-1";
                case "ABL8001":
                    return "ABL 800-1";
                case "ABL800_2":
                    return "ABL 800-2";
                case "ABL8002":
                    return "ABL 800-2";
                case "ABL800_3":
                    return "ABL 800-3";
                case "ABL8003":
                    return "ABL 800-3";
                default:
                    return analyzer_code;
            }
        }

        // полное название анализатора по коду
        private string GetAnalyzerCode(string analyzer_fullName)
        {
            switch (analyzer_fullName)
            {
                case "ACL TOP 700":
                    return "ACLTOP";
                case "ACL TOP 300":
                    return "ACLTP300";
                case "ACL TOP 750":
                    return "ACL750";
                case "Alinity c":
                    return "ALINITC";
                case "Cobas c311":
                    return "COB311";
                case "Mindray BS620":
                    return "MINBS620";
                case "Architect c4000":
                    return "A4000";
                case "Capillarys 2":
                    return "CAPIL2";
                case "SAPPHIRE 400":
                    return "SAPPHIRE";
                case "Alinity i":
                    return "ALINITY";
                case "Architect i2000":
                    return "ARI2000";
                case "NEPH 630":
                    return "BNPROSP";
                case "Cobas e411":
                    return "COBE411";
                case "Architect (БАК лаб)":
                    return "ARCHT";
                case "Architect(2) (БАК лаб)":
                    return "ARCH2";
                case "Ortho Autovue":
                    return "ORTHO";
                default:
                    return analyzer_fullName;
            }
        }

        // старт репортера
        public void StartReporter()
        {
            try
            {
                reportlogger.Log($"Начало формирования отчета по нагрузке анализаторов. Дата формирования: {DateTime.Now.ToString()}");

                List<TestRecord> records = new List<TestRecord>();

                validateDateFrom = DateTime.Today.AddDays(-1);
                validateDateTo = DateTime.Today.AddDays(-1).AddHours(23).AddMinutes(59).AddSeconds(59);
                //validateDateFrom = new DateTime(2026, 05, 12, 00, 00, 0);
                //validateDateTo = new DateTime(2026, 05, 12, 23, 59, 0);

                reportlogger.Log($"C: {validateDateFrom} По: {validateDateTo}");

                #region КДЛ

                reportlogger.Log($"Выгрузка данных из КДЛ (KDLReportView)");

                //string connectionString = "Server=YOUR_SERVER;Database=YOUR_DATABASE;User Id=YOUR_USER;Password=YOUR_PASSWORD;";
                string connectionString = "Server=CGM-APP11\\SQLCGMAPP11;Database=KDLPROD;MultipleActiveResultSets=true;TrustServerCertificate=True;";
                connectionString = string.Concat(connectionString, $"User Id = {user}; Password = {password}");

                /*
                string query = "SELECT kv.RID, kv.test_code, kv.analyzer, kv.ValidationDate FROM KDLPROD..KDLReportView kv " +
                    "WHERE kv.ValidationDate >= @validationDateFrom AND kv.ValidationDate <= @validationDateTo " +
                    "AND kv.discipline NOT IN ('Гематологические исследования', 'Исследование мочи') " +
                    "AND kv.analyzer NOT IN ('SYSTEM')";
                */

                string query = "SELECT kv.RID, kv.test_code, kv.analyzer, kv.ValidationDate FROM KDLPROD..KDLReportView kv " +
                    "WHERE kv.ValidationDate >= @validationDateFrom AND kv.ValidationDate <= @validationDateTo " +
                    "AND kv.analyzer NOT IN ('SYSTEM')";


                //List<TestRecord> records = new List<TestRecord>();

                // Получение данных из БД
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();

                    SqlCommand command = new SqlCommand(query, connection);
                    command.CommandTimeout = 120;

                    using (command)
                    {
                        // создаем параметры для дат валидации
                        SqlParameter validationFromParam = new SqlParameter("@validationDateFrom", validateDateFrom);
                        command.Parameters.Add(validationFromParam);
                        SqlParameter validationToParam = new SqlParameter("@validationDateTo", validateDateTo);
                        command.Parameters.Add(validationToParam);

                        reportlogger.Log($"{command.CommandText}");

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.HasRows)
                            {
                                while (reader.Read())
                                {
                                    records.Add(new TestRecord
                                    {
                                        RID = reader["RID"].ToString(),
                                        TestCode = reader["test_code"].ToString(),
                                        Analyzer = reader["analyzer"].ToString(),
                                        //Analyzer = GetAnalyzerFullName(reader["analyzer"].ToString()),
                                        ValidationDateTime = Convert.ToDateTime(reader["ValidationDate"])
                                    });
                                }

                                reportlogger.Log($"Данные получены.");
                            }
                        }
                    }
                }

                #endregion

                #region  БАК

                reportlogger.Log($"Выгрузка данных из БАК (Qlick_tests)");

                string connectionStringBAK = "Server=CGM-DATA01\\CGMSQL;Database=LABETT;MultipleActiveResultSets=true;TrustServerCertificate=True;";
                connectionStringBAK = string.Concat(connectionStringBAK, $"User Id = {userBak}; Password = {passwordBak}");

                string queryBAK = "SELECT qt.RID, qt.test_code, qt.analyzer, qt.validation_date FROM Qlick_tests qt " +
                                  "WHERE qt.validation_date >= @validationDateFrom AND qt.validation_date <= @validationDateTo AND qt.discipline IN ('СЕРОЛОГИЯ')";

                // Получение данных из БД
                using (SqlConnection connection = new SqlConnection(connectionStringBAK))
                {
                    connection.Open();

                    SqlCommand command = new SqlCommand(queryBAK, connection);
                    command.CommandTimeout = 120;

                    using (command)
                    {
                        // создаем параметры для дат валидации
                        SqlParameter validationFromParam = new SqlParameter("@validationDateFrom", validateDateFrom);
                        command.Parameters.Add(validationFromParam);
                        SqlParameter validationToParam = new SqlParameter("@validationDateTo", validateDateTo);
                        command.Parameters.Add(validationToParam);

                        reportlogger.Log($"{command.CommandText}");

                        using (SqlDataReader reader = command.ExecuteReader())
                        {
                            if (reader.HasRows)
                            {
                                while (reader.Read())
                                {
                                    records.Add(new TestRecord
                                    {
                                        RID = reader["RID"].ToString(),
                                        TestCode = reader["test_code"].ToString(),
                                        Analyzer = reader["analyzer"].ToString(),
                                        //Analyzer = GetAnalyzerFullName(reader["analyzer"].ToString()),
                                        ValidationDateTime = Convert.ToDateTime(reader["validation_date"])
                                    });
                                }

                                reportlogger.Log($"Данные получены.");
                            }
                        }
                    }
                }

                #endregion

                string fileName = "Отчет по нагрузке анализаторов " + validateDateFrom.ToShortDateString();
                string filePath = AppDomain.CurrentDomain.BaseDirectory + "\\" + fileName + ".xlsx";

                // Создание Excel файла
                reportlogger.Log($"Фомрирование Excel отчета...");
                //CreateExcelReport(records, "Отчет по нагрузке.xlsx");
                CreateExcelReport(records, filePath);

                reportlogger.Log($"Отправка отчета на почту.");
                try
                {
                    // отправка отчета на email
                    var mailSettings = settings.GetSettings(ReportKey);
                    var emailService = new MailSender(reportlogger, mailSettings.emailsTo, mailSettings.mail_subject, mailSettings.mail_body);

                    emailService.SendEmailAsync(filePath);
                }
                catch(Exception ex)
                {
                    reportlogger.Log(ex.ToString());
                }
            }
            catch(Exception ex)
            {
                reportlogger.Log($"Ошибка формирования отчета {ex}");
            }   
        }

        // обертка для стартера отчета, которая будет выполнять повторные попытки запуска
        public async Task StartReporterWithRetryAsync()
        {
            int attempt = 1;
            while (attempt <= MaxRetryAttempts)
            {
                try
                {
                    reportlogger.Log($"Попытка формирования отчета № {attempt}");
                    StartReporter(); 
                    return;
                }
                catch(Exception ex)
                {
                    reportlogger.Log($"Попытка {attempt} не удалась: {ex.Message}");
                    if (attempt == MaxRetryAttempts)
                    {
                        reportlogger.Log($"Все {MaxRetryAttempts} попыток завершились ошибкой. Отчет не сформирован.");
                        throw; 
                    }
                    reportlogger.Log($"Повтор через {RetryDelay.TotalMinutes} минут...");
                    await Task.Delay(RetryDelay);
                    attempt++;
                }
            }
        }

        // Формируем отчет
        public void CreateExcelReport(List<TestRecord> records, string filePath)
        {
            //ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage.License.SetNonCommercialPersonal("FNKC");

            using (var package = new ExcelPackage())
            {
                var worksheet = package.Workbook.Worksheets.Add("Нагрузка анализаторов");

                // Получаем все уникальные анализаторы
                var analyzersUnique = records.Select(r => r.Analyzer).Distinct().OrderBy(a => a).ToList();
                // сортируем анализаторы по типу
                var analyzersInfo = analyzersUnique.Select(a => new { Name = a, Type = GetAnalyzerType(a) })
                            .OrderBy(a => typeOrder.IndexOf(a.Type)) // получаем индекс типа в этом списке и сортируем по этому индексу в порядке, заданном в typeOrder
                            .ThenBy(a => a.Name) // внутри каждой группы одинаковых типов сортируем по алфавиту по полю Name
                            .ToList();

                var analyzers = analyzersInfo.Select(a => a.Name).ToList();
                var analyzerTypes = analyzersInfo.Select(a => a.Type).ToList();

                // Группировка по типам для объединения ячеек
                var typeGroups = new List<(string Type, int StartCol, int EndCol)>();
                string currentType = null;
                int startIdx = 0;

                for (int i = 0; i < analyzerTypes.Count; i++)
                {
                    if (currentType == null)
                    {
                        currentType = analyzerTypes[i];
                        startIdx = i;
                    }
                    else if (analyzerTypes[i] != currentType)
                    {
                        typeGroups.Add((currentType, startIdx + 2, i + 1)); // +2 потому что первый столбец - "Часовой интервал"
                        currentType = analyzerTypes[i];
                        startIdx = i;
                    }
                }
                if (currentType != null)
                    typeGroups.Add((currentType, startIdx + 2, analyzerTypes.Count + 1));

                // Теперь формируем Excel. Добавляем строку с типами (строка 1)
                // Строка 2 будет содержать названия анализаторов
                // Строка 3: "Часовой интервал" и данные

                // Заголовок "Часовой интервал" для строки 1 и 2 объединим по вертикали (ячейки A1 и A2)
                worksheet.Cells[1, 1].Value = "Часовой интервал";
                worksheet.Cells[2, 1].Value = ""; // пусто, но объединим
                using (var range = worksheet.Cells[1, 1, 2, 1])
                {
                    range.Merge = true;
                    range.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                    range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    range.Style.Font.Bold = true;
                    range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    range.Style.Fill.BackgroundColor.SetColor(Color.LightGray);
                }

                // Заполняем строку типов (строка 1, столбцы со 2-го)
                foreach (var group in typeGroups)
                {
                    var cell = worksheet.Cells[1, group.StartCol, 1, group.EndCol];
                    cell.Merge = true;
                    cell.Value = group.Type;
                    cell.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    cell.Style.Font.Bold = true;
                    cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    // Цвет для типа (берём цвет анализатора, можно задать свой для типа)
                    var typeColor = GetColorForType(group.Type);
                    cell.Style.Fill.BackgroundColor.SetColor(typeColor);
                }

                // Строка 2: названия анализаторов
                for (int col = 0; col < analyzers.Count; col++)
                {
                    var cell = worksheet.Cells[2, col + 2];
                    //cell.Value = analyzers[col];
                    cell.Value = GetAnalyzerFullName(analyzers[col]); // для вывода полных названий анализаторов
                    cell.Style.Font.Bold = true;
                    cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    cell.Style.Fill.BackgroundColor.SetColor(GetColorForType(analyzerTypes[col]));
                }

                // Заголовок "ИТОГО по часам" также объединим на двух строках (столбец последний)
                int totalColumn = analyzers.Count + 2;
                worksheet.Cells[1, totalColumn].Value = "ИТОГО по часам";
                worksheet.Cells[2, totalColumn].Value = "";
                using (var range = worksheet.Cells[1, totalColumn, 2, totalColumn])
                {
                    range.Merge = true;
                    range.Style.VerticalAlignment = ExcelVerticalAlignment.Center;
                    range.Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;
                    range.Style.Font.Bold = true;
                    range.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    range.Style.Fill.BackgroundColor.SetColor(Color.LightGray);
                }

                // словарь, где ключ — это int (номер часа от 0 до 23), а значение — еще один словарь: Dictionary<string, int>.
                // Внутренний словарь будет хранить пары: имя анализатора - количество(счетчик)
                // Итоговый словарь: час -> анализатор -> количество
                var data = new Dictionary<int, Dictionary<string, int>>();

                // Определяем, какие анализаторы требуют подсчёта уникальных RID
                var uniqueAnalyzers = analyzerRules
                    .Where(kv => kv.Value.Type == "Гематология" || kv.Value.Type == "Анализаторы мочи")
                    .Select(kv => kv.Key)
                    .ToHashSet();

                // Временное хранилище уникальных RID для анализаторов из uniqueAnalyzers
                var uniqueRids = new Dictionary<int, Dictionary<string, HashSet<string>>>();

                // Цикл по всем часам суток
                for (int hour = 0; hour < 24; hour++)
                {
                    // Для каждого часа создается новый пустой внутренний словарь
                    data[hour] = new Dictionary<string, int>();
                    foreach (var analyzer in analyzers)
                    {
                        data[hour][analyzer] = 0; // начальная инициализация нулями
                    }
                }

                // Заполнение данных из records
                foreach (var record in records)
                {
                    int hour = record.ValidationDateTime.Hour;

                    if (uniqueAnalyzers.Contains(record.Analyzer))
                    {
                        // Для гематологии и анализаторов мочи – собираем уникальные RID
                        if (!uniqueRids.ContainsKey(hour))
                            uniqueRids[hour] = new Dictionary<string, HashSet<string>>();

                        if (!uniqueRids[hour].ContainsKey(record.Analyzer))
                            uniqueRids[hour][record.Analyzer] = new HashSet<string>();

                        uniqueRids[hour][record.Analyzer].Add(record.RID);
                    }
                    else
                    {
                        // Для остальных анализаторов – просто увеличиваем счётчик тестов
                        // существует ли час во внешнем словаре и существует ли анализатор во внутреннем словаре для этого часа
                        if (data.ContainsKey(hour) && data[hour].ContainsKey(record.Analyzer))
                        {
                            data[hour][record.Analyzer]++;
                        }
                    } 
                }

                // Заменяем временные множества на количество уникальных RID для анализаторов гематологии и анализаторов мочи
                foreach (var hour in uniqueRids.Keys)
                {
                    foreach (var kv in uniqueRids[hour])
                    {
                        data[hour][kv.Key] = kv.Value.Count;
                    }
                }

                // Заполнение строк (начиная с 3 строки)
                for (int row = 0; row < 24; row++)
                {
                    worksheet.Cells[row + 3, 1].Value = $"{row:D2}:00 - {row:D2}:59";

                    int totalTestsForHour = 0;
                    for (int col = 0; col < analyzers.Count; col++)
                    {
                        int count = data[row][analyzers[col]];
                        // Строка 1 – типы анализаторов(объединённые ячейки)
                        // Строка 2 – названия анализаторов
                        // Данные должны начинаться с строки 3
                        var cell = worksheet.Cells[row + 3, col + 2];
                        cell.Value = count;

                        // Применение цветов на основе значения
                        if (count > 1000)
                        {
                            cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                            cell.Style.Fill.BackgroundColor.SetColor(Color.LightCoral);
                            cell.Style.Font.Color.SetColor(Color.White);
                            cell.Style.Font.Bold = true;
                        }
                        else if (count > 100)
                        {
                            cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                            cell.Style.Fill.BackgroundColor.SetColor(Color.Orange);
                            cell.Style.Font.Color.SetColor(Color.Black);
                        }

                        totalTestsForHour += count;
                    }
                    // Итого по часам
                    worksheet.Cells[row + 3, totalColumn].Value = totalTestsForHour;
                }

                // Итоговая строка 
                int totalRow = 27; // 24 строки данных + 1 (первая строка типов) + 1 (вторая строка анализаторов) + 1 (заголовок?) – уточним: сначала идут строки 1 и 2 заголовков,
                                       // потом данные с 3 по 26 (24 строки) 
                                       // Пересчитаем: строки 1-2 заголовки, строки 3-26 данные (24 строки). Итог будет на строке 28.
               //totalRow = 28;
                worksheet.Cells[totalRow, 1].Value = "ВСЕГО за сутки:";

                for (int col = 0; col < analyzers.Count; col++)
                {
                    int totalForAnalyzer = 0;
                    for (int hour = 0; hour < 24; hour++)
                    {
                        totalForAnalyzer += data[hour][analyzers[col]];
                    }
                    worksheet.Cells[totalRow, col + 2].Value = totalForAnalyzer;
                }

                // Общий итог по всем тестам

                worksheet.Cells[totalRow, totalColumn].Value = records.Count;

                // Форматирование итоговой строки
                using (var totalRowRange = worksheet.Cells[totalRow, 1, totalRow, totalColumn])
                {
                    totalRowRange.Style.Font.Bold = true;
                    totalRowRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    totalRowRange.Style.Fill.BackgroundColor.SetColor(Color.LightYellow);
                }

                // Автоподбор ширины столбцов
                worksheet.Cells.AutoFitColumns();

                // Установка минимальной ширины для столбца "ИТОГО по часам"
                if (worksheet.Column(totalColumn).Width < 20)
                    worksheet.Column(totalColumn).Width = 20;

                // Применение границ ко всей таблице
                //int lastRow = totalRow;
                //int lastCol = analyzers.Count + 2;

                var tableRange = worksheet.Cells[1, 1, totalRow, totalColumn];

                // Установка всех границ
                using (var range = tableRange)
                {
                    range.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                    range.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                    range.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                    range.Style.Border.Right.Style = ExcelBorderStyle.Thin;

                }

                // Дополнительная настройка: зафиксировать заголовки (первые две строки)
                // Закрепление строк 1-2 и столбца 1
                worksheet.View.FreezePanes(3, 2);

                // Дополнительное форматирование для первой колонки (закрепленной)
                //using (var firstColumn = worksheet.Cells[2, 1, totalRow, 1])
                using (var firstColumn = worksheet.Cells[3, 1, totalRow, 1])
                {
                    firstColumn.Style.Font.Bold = true;
                    firstColumn.Style.Border.Right.Style = ExcelBorderStyle.Medium;
                    firstColumn.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    firstColumn.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(240, 240, 240));
                }

                // Сохранение файла
                FileInfo excelFile = new FileInfo(filePath);
                package.SaveAs(excelFile);

                reportlogger.Log($"Отчет успешно сформирован.");
            }
        }

        #region формирование excel, старый вариант
        static void CreateExcelReport_(List<TestRecord> records, string filePath)
        {
            //ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage.License.SetNonCommercialPersonal("FNKC");

            using (var package = new ExcelPackage())
            {
                var worksheet = package.Workbook.Worksheets.Add("КДЛ нагрузка анализаторов");

                // Получаем все уникальные анализаторы
                var analyzers = records.Select(r => r.Analyzer).Distinct().OrderBy(a => a).ToList();

                // Создаем временные интервалы (часы с 0 до 23)
                // список, который будет содержать временные интервалы
                var timeSlots = new List<string>();
                for (int hour = 0; hour < 24; hour++)
                {
                    timeSlots.Add($"{hour:D2}:00 - {hour:D2}:59"); // форматируем добавляя вначале 0
                }

                // Заголовки
                worksheet.Cells[1, 1].Value = "Часовой интервал";
                for (int i = 0; i < analyzers.Count; i++)
                {
                    worksheet.Cells[1, i + 2].Value = analyzers[i];
                }

                // Строка итогов
                worksheet.Cells[1, analyzers.Count + 2].Value = "ИТОГО по часам";

                // Подсчет данных

                // словарь, где ключ — это int (номер часа от 0 до 23), а значение — еще один словарь: Dictionary<string, int>.
                // Внутренний словарь будет хранить пары: имя анализатора - количество(счетчик)
                var data = new Dictionary<int, Dictionary<string, int>>();
                // Цикл по всем часам суток
                for (int hour = 0; hour < 24; hour++)
                {
                    // Для каждого часа создается новый пустой внутренний словарь
                    data[hour] = new Dictionary<string, int>();
                    foreach (var analyzer in analyzers)
                    {
                        data[hour][analyzer] = 0;
                    }
                }

                // Заполнение данных
                foreach (var record in records)
                {
                    int hour = record.ValidationDateTime.Hour;
                    // существует ли час во внешнем словаре и существует ли анализатор во внутреннем словаре для этого часа
                    if (data.ContainsKey(hour) && data[hour].ContainsKey(record.Analyzer))
                    {
                        data[hour][record.Analyzer]++;
                    }
                }

                // Заполнение Excel
                for (int row = 0; row < 24; row++)
                {
                    worksheet.Cells[row + 2, 1].Value = timeSlots[row];

                    int totalTestsForHour = 0;
                    for (int col = 0; col < analyzers.Count; col++)
                    {
                        int count = data[row][analyzers[col]];

                        //worksheet.Cells[row + 2, col + 2].Value = count;
                        //totalTestsForHour += count;

                        var cell = worksheet.Cells[row + 2, col + 2];
                        cell.Value = count;

                        // Применение цветов на основе значения
                        if (count > 1000)
                        {
                            cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                            cell.Style.Fill.BackgroundColor.SetColor(Color.LightCoral);
                            cell.Style.Font.Color.SetColor(Color.White);
                            cell.Style.Font.Bold = true;
                        }
                        else if (count > 100)
                        {
                            cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
                            cell.Style.Fill.BackgroundColor.SetColor(Color.Orange);
                            cell.Style.Font.Color.SetColor(Color.Black);
                        }

                        totalTestsForHour += count;
                    }

                    // Итого по часам
                    worksheet.Cells[row + 2, analyzers.Count + 2].Value = totalTestsForHour;
                }

                // Добавляем строку с общими итогами по каждому анализатору
                int totalRow = 27; // 24 строки + 2 (заголовок и смещение) + 1
                worksheet.Cells[totalRow, 1].Value = "ВСЕГО за сутки:";

                for (int col = 0; col < analyzers.Count; col++)
                {
                    int totalForAnalyzer = 0;
                    for (int hour = 0; hour < 24; hour++)
                    {
                        totalForAnalyzer += data[hour][analyzers[col]];
                    }
                    worksheet.Cells[totalRow, col + 2].Value = totalForAnalyzer;
                }

                // Общий итог по всем тестам
                int grandTotal = records.Count;
                worksheet.Cells[totalRow, analyzers.Count + 2].Value = grandTotal;

                // Форматирование
                using (var range = worksheet.Cells[1, 1, 1, analyzers.Count + 2])
                {
                    range.Style.Font.Bold = true;
                    range.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                    range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightGray);
                }

                using (var range = worksheet.Cells[totalRow, 1, totalRow, analyzers.Count + 2])
                {
                    range.Style.Font.Bold = true;
                    range.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid;
                    range.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightYellow);
                }



                worksheet.Cells.AutoFitColumns();

                // Применение границ ко всей таблице
                int lastRow = totalRow;
                int lastCol = analyzers.Count + 2;

                var tableRange = worksheet.Cells[1, 1, lastRow, lastCol];

                // Установка всех границ
                using (var range = tableRange)
                {
                    range.Style.Border.Top.Style = ExcelBorderStyle.Thin;
                    range.Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
                    range.Style.Border.Left.Style = ExcelBorderStyle.Thin;
                    range.Style.Border.Right.Style = ExcelBorderStyle.Thin;

                }

                // Закрепить первый столбец
                worksheet.View.FreezePanes(1, 2);

                // Дополнительное форматирование для первой колонки (закрепленной)
                using (var firstColumn = worksheet.Cells[2, 1, lastRow, 1])
                {
                    firstColumn.Style.Font.Bold = true;
                    firstColumn.Style.Border.Right.Style = ExcelBorderStyle.Medium;
                    firstColumn.Style.Fill.PatternType = ExcelFillStyle.Solid;
                    firstColumn.Style.Fill.BackgroundColor.SetColor(Color.FromArgb(240, 240, 240));
                }

                // Сохранение файла
                FileInfo excelFile = new FileInfo(filePath);
                package.SaveAs(excelFile);

                Console.WriteLine("Отчет успешно сформирован");
            }
        }
        #endregion

        // получаем тип анализатора по названию
        private string GetAnalyzerType(string analyzerName)
        {
            if (string.IsNullOrWhiteSpace(analyzerName))
                return "Прочие";

            foreach (var rule in analyzerRules)
            {
                if (analyzerName.Contains(rule.Key))
                    return rule.Value.Type;
            }
            return "Прочие";
        }

        // получаем цвет для типа
        private Color GetColorForType(string type)
        {
            var rule = analyzerRules.Values.FirstOrDefault(r => r.Type == type);
            if (rule != default)
                return rule.Color;

            return type switch
            {
                "Прочие" => Color.LightGray,
                _ => Color.White
            };
        }
    }


}
