namespace AnalyzersWorkloadReporter
{
    public class Worker : BackgroundService
    {
        private Logger logger;

        // таймеры
        private Timer _timer;
        private Timer weeklyTimer;
        private Timer dailyKMtimer;
        private Timer monthDocOrdersTimer;
        private Timer monthMyelogramTimer;
        private Timer dailyUnexecutedTimer;
        private Timer dailyStaffWorkloadTimer;

        Reporter reporter; // отчетник по нагрузке

        private readonly BoneMarrowReporter boneMarrowReporter;       // отчетник по пунктатам
        private readonly StaffWorkloadReporter staffWorkloadReporter; // отчетник по нагрузке врачей
        private readonly DoctorsOrdersReporter doctorsOrdersReporter; // отчетник контролю назначений врачей отделений
        private readonly Myelogram30Form myelo30FormReporter;         // отчетник по миеолограммам и цитохиии
        private readonly UnexecutedInvReporter unexecutedReporter;    // отчетник по невыполненным исследованиям

        // День недели и время для запуска отчёта по пунктатам КМ
        //private readonly DayOfWeek boneMarrowReportDay = DayOfWeek.Monday;
        //private readonly TimeSpan boneMarrowReportTime = new TimeSpan(9, 0, 0);

        // оставил для еженедельного отчета
        private readonly DayOfWeek boneMarrowReportDay = DayOfWeek.Monday;
        private readonly TimeSpan boneMarrowReportTime = new TimeSpan(09, 10, 0);
        //private readonly TimeSpan boneMarrowReportTime = new TimeSpan(10, 40, 0);

        // настройки ежемесячного отчета по миелограмме
        private readonly int myeloReportDay = 1;
        private readonly TimeSpan myeloReportTime = new TimeSpan(10, 00, 0);

        public Worker(Logger logger)
        {
            this.logger = logger;
            reporter = new Reporter();
            boneMarrowReporter = new BoneMarrowReporter(logger);
            doctorsOrdersReporter = new DoctorsOrdersReporter(logger);
            myelo30FormReporter = new Myelogram30Form(logger);
            unexecutedReporter = new UnexecutedInvReporter(logger);
            staffWorkloadReporter = new StaffWorkloadReporter(logger);
        }

        protected override async Task ExecuteAsync(CancellationToken stoppingToken)
        {

            logger.Log("Служба формирования отчетов запущена");

            // Настраиваем расписание
            ScheduleDailyReport();             // ежедневный отчет (по нагрузке анализаторов)
            //~ScheduleWeeklyReport();         // еженедельный отчет (по кол-ву пунктатов КМ)
            ScheduleDailyKMReport();           // ежедневный отчет (по кол-ву пунктатов КМ)
            ScheduleMonthDocOrdersReport();    // ежемесячный (назначения врачей)
            ScheduleMonthMyelogramReport();    // ежемесячный по миелограммам и цитохимии (30 форма)
            ScheduleDailyUnexecutedReport();   // ежедневный отчет по невыполненным исследованиям (КДЛ)
            ScheduleDailyStaffWorkloadReport();// ежедневный отчет (по нагрузке анализаторов)

            await Task.CompletedTask;
        }

        // настраиваем расписание
        private void ScheduleDailyReport()
        {
            var now = DateTime.Now;
            var scheduledTime = new DateTime(now.Year, now.Month, now.Day, 09, 00, 0);
            //var scheduledTime = new DateTime(now.Year, now.Month, now.Day, 16, 43, 0);

            if (now > scheduledTime)
                scheduledTime = scheduledTime.AddDays(1);

            var timeUntilFirstRun = scheduledTime - now;

            logger.Log($"Отчет по нагрузке анализаторов. Первый запуск запланирован на {scheduledTime:yyyy-MM-dd HH:mm:ss}");

            /*
            _timer = new Timer(_ =>
            {
                //logger.Log($"Ежедневный запуск отчёта в {DateTime.Now}");
                try
                {
                    logger.Log($"Ежедневный запуск отчёта в {DateTime.Now}");
                    reporter.StartReporter();
                }
                catch (Exception ex)
                {
                    logger.Log(ex.ToString());
                }

                logger.Log($"Следующий запуск отчёта в {DateTime.Now.AddDays(1):yyyy-MM-dd HH:mm}");
            }
            , null, timeUntilFirstRun, TimeSpan.FromDays(1));
            */

            // замена на асинхронный вызов, чтобы не блокировать таймер
            _timer = new Timer(_ =>
            {
                Task.Run(async () =>
                {
                    try
                    {
                        logger.Log($"Ежедневный запуск отчёта в {DateTime.Now}");
                        await reporter.StartReporterWithRetryAsync();
                    }
                    catch (Exception ex)
                    {
                        logger.Log($"Ошибка после всех попыток перезапуска: {ex}");
                    }
                    logger.Log($"Следующий запуск отчёта в {DateTime.Now.AddDays(1):yyyy-MM-dd HH:mm}");
                });
            }, null, timeUntilFirstRun, TimeSpan.FromDays(1));
        }

        // ежедневный отчет по пунктатам
        private void ScheduleDailyKMReport()
        {
            var now = DateTime.Now;
            var scheduledTime = new DateTime(now.Year, now.Month, now.Day, 09, 05, 0);
            //var scheduledTime = new DateTime(now.Year, now.Month, now.Day, 12, 32, 0);

            if (now > scheduledTime)
                scheduledTime = scheduledTime.AddDays(1);

            var timeUntilFirstRun = scheduledTime - now;

            logger.Log($"Отчет по пунктатам. Первый запуск запланирован на {scheduledTime:yyyy-MM-dd HH:mm:ss}");

            dailyKMtimer = new Timer(_ =>
            {
                // Даты по которым будем формировать отчет
                //DateTime dateFrom = DateTime.Today.AddDays(-7); // для тестирования
                DateTime dateFrom = DateTime.Today.AddDays(-1);
                DateTime dateTo = DateTime.Today.AddDays(-1).AddHours(23).AddMinutes(59).AddSeconds(59);

                logger.Log($"Вызов отчёта с датами: {dateFrom:yyyy-MM-dd HH:mm:ss} - {dateTo:yyyy-MM-dd HH:mm:ss}");

                //logger.Log($"Ежедневный запуск отчёта в {DateTime.Now}");
                try
                {
                    logger.Log($"Ежедневный запуск отчёта в {DateTime.Now}");
                    boneMarrowReporter.GenerateReportAsync(dateFrom, dateTo);
                }
                catch (Exception ex)
                {
                    logger.Log(ex.ToString());
                }

                logger.Log($"Следующий запуск отчёта в {DateTime.Now.AddDays(1):yyyy-MM-dd HH:mm}");
            }
            , null, timeUntilFirstRun, TimeSpan.FromDays(1));
        }

        #region ежедневный отчет по нагрузке сотрудников
        private void ScheduleDailyStaffWorkloadReport()
        {
            var now = DateTime.Now;
            var scheduledTime = new DateTime(now.Year, now.Month, now.Day, 09, 15, 0);
            //var scheduledTime = new DateTime(now.Year, now.Month, now.Day, 12, 18, 0);

            if (now > scheduledTime)
                scheduledTime = scheduledTime.AddDays(1);

            var timeUntilFirstRun = scheduledTime - now;

            logger.Log($"Отчет по нагрузке сотрудников. Первый запуск запланирован на {scheduledTime:yyyy-MM-dd HH:mm:ss}");

            dailyStaffWorkloadTimer = new Timer(_ =>
            {
                // Даты по которым будем формировать отчет
                //DateTime dateFrom = DateTime.Today.AddDays(-7); // для тестирования
                DateTime dateFrom = DateTime.Today.AddDays(-1);
                DateTime dateTo = DateTime.Today.AddDays(-1).AddHours(23).AddMinutes(59).AddSeconds(59);

                logger.Log($"Вызов отчёта с датами: {dateFrom:yyyy-MM-dd HH:mm:ss} - {dateTo:yyyy-MM-dd HH:mm:ss}");

                //logger.Log($"Ежедневный запуск отчёта в {DateTime.Now}");
                try
                {
                    logger.Log($"Ежедневный запуск отчёта в {DateTime.Now}");
                    staffWorkloadReporter.GenerateReportAsync(dateFrom, dateTo);
                }
                catch (Exception ex)
                {
                    logger.Log(ex.ToString());
                }

                logger.Log($"Следующий запуск отчёта в {DateTime.Now.AddDays(1):yyyy-MM-dd HH:mm}");
            }
            , null, timeUntilFirstRun, TimeSpan.FromDays(1));
        }
        #endregion

        #region ежемесячный отчет по назначениям врачей
        // ежемесячный отчет по назначениям врачей
        private void ScheduleMonthDocOrdersReport() 
        {
            var now = DateTime.Now;
            // Целевое время – 1-е число текущего месяца в 09:10
            var scheduledTime = new DateTime(now.Year, now.Month, 1, 9, 10, 0);
            //var scheduledTime = new DateTime(now.Year, now.Month, now.Day, 10, 37, 0); // для теста

            if (now > scheduledTime)
                scheduledTime = scheduledTime.AddMonths(1);

            var timeUntilFirstRun = scheduledTime - now;

            logger.Log($"Ежемесячный отчёт по назначениям врачей запланирован на {scheduledTime:yyyy-MM-dd HH:mm:ss}");

            // Создаём таймер с бесконечным периодом (сработает один раз)
            if (monthDocOrdersTimer == null)
            {
                monthDocOrdersTimer = new Timer(MonthDocOrdersTimerCallback, null, timeUntilFirstRun, Timeout.InfiniteTimeSpan);
            }
            else
            {
                monthDocOrdersTimer.Change(timeUntilFirstRun, Timeout.InfiniteTimeSpan);
            }
        }

        // Callback для ежемесячного таймера. Выполняет отчёт и перепланирует следующий запуск.
        private void MonthDocOrdersTimerCallback(object state)
        {
            Task.Run(async () =>
            {
                try
                {
                    logger.Log($"Запуск ежемесячного отчёта по назначениям врачей в {DateTime.Now}");

                    // За прошлый месяц: с первого числа прошлого месяца по последнее число включительно
                    DateTime startDate = new DateTime(DateTime.Now.Year, DateTime.Now.Month, 1).AddMonths(-1);
                    DateTime endDate = startDate.AddMonths(1).AddSeconds(-1); // 23:59:59 последнего дня

                    logger.Log($"Период отчёта: с {startDate:dd.MM.yyyy} по {endDate:dd.MM.yyyy}");
                    await doctorsOrdersReporter.GenerateReportAsync(startDate, endDate);
                }
                catch (Exception ex)
                {
                    logger.Log($"Ошибка в ежемесячном отчёте: {ex}");
                }
                finally
                {
                    // Перепланируем следующий запуск на следующее 1-е число
                    var now = DateTime.Now;
                    var nextScheduled = new DateTime(now.Year, now.Month, 1, 9, 10, 0).AddMonths(1);
                    if (now > nextScheduled)
                        nextScheduled = nextScheduled.AddMonths(1);
                    var nextDue = nextScheduled - now;
                    logger.Log($"Следующий ежемесячный отчёт в {nextScheduled:yyyy-MM-dd HH:mm:ss}");
                    monthDocOrdersTimer.Change(nextDue, Timeout.InfiniteTimeSpan);
                }
            });
        }
        #endregion

        #region ежемесячный отчет по миелограммам
        // Планирует первый запуск ежемесячного отчёта по миелограммам.
        private void ScheduleMonthMyelogramReport()
        {
            var now = DateTime.Now;
            var scheduledTime = GetNextMyelogramRun(now);
            var timeUntilFirstRun = scheduledTime - now;

            logger.Log($"Ежемесячный отчёт по миелограммам запланирован на {scheduledTime:yyyy-MM-dd HH:mm:ss}");

            if (monthMyelogramTimer == null)
            {
                monthMyelogramTimer = new Timer(MonthMyelogramTimerCallback, null,
                    timeUntilFirstRun, Timeout.InfiniteTimeSpan);
            }
            else
            {
                monthMyelogramTimer.Change(timeUntilFirstRun, Timeout.InfiniteTimeSpan);
            }
        }

        // Возвращает ближайшую дату запуска отчёта по миелограммам относительно from.
        // Если настроенный день (myeloReportDay) больше числа дней в месяце — берётся последний день.
        private DateTime GetNextMyelogramRun(DateTime from)
        {
            int day = Math.Min(myeloReportDay, DateTime.DaysInMonth(from.Year, from.Month));
            var scheduled = new DateTime(from.Year, from.Month, day,
                myeloReportTime.Hours, myeloReportTime.Minutes, myeloReportTime.Seconds);

            if (from >= scheduled)
            {
                var next = from.AddMonths(1);
                day = Math.Min(myeloReportDay, DateTime.DaysInMonth(next.Year, next.Month));
                scheduled = new DateTime(next.Year, next.Month, day,
                    myeloReportTime.Hours, myeloReportTime.Minutes, myeloReportTime.Seconds);
            }

            return scheduled;
        }

        // Callback ежемесячного таймера по миелограммам.
        private void MonthMyelogramTimerCallback(object state)
        {
            Task.Run(async () =>
            {
                try
                {
                    logger.Log($"Запуск ежемесячного отчёта по миелограммам в {DateTime.Now}");

                    // Отчёт всегда за предыдущий месяц (1-е число – последний день, 23:59:59)
                    var now = DateTime.Now;
                    DateTime startDate = new DateTime(now.Year, now.Month, 1).AddMonths(-1);
                    DateTime endDate = startDate.AddMonths(1).AddSeconds(-1);

                    //DateTime startDate = new DateTime(2026, 11, 1);
                    //DateTime endDate = new DateTime(2026, 12, 11, 12, 59, 59);
                    endDate = endDate.Date;

                    logger.Log($"Период отчёта: с {startDate:dd.MM.yyyy} по {endDate:dd.MM.yyyy}");
                    await myelo30FormReporter.GenerateReportAsync(startDate, endDate);
                }
                catch (Exception ex)
                {
                    logger.Log($"Ошибка в ежемесячном отчёте по миелограммам: {ex}");
                }
                finally
                {
                    // Перепланируем следующий запуск
                    var now = DateTime.Now;
                    var nextScheduled = GetNextMyelogramRun(now);
                    var nextDue = nextScheduled - now;
                    logger.Log($"Следующий ежемесячный отчёт по миелограммам в {nextScheduled:yyyy-MM-dd HH:mm:ss}");
                    monthMyelogramTimer.Change(nextDue, Timeout.InfiniteTimeSpan);
                }
            });
        }
        #endregion

        #region ежедневный отчет по невыполненным исследованиям
        private void ScheduleDailyUnexecutedReport()
        {
            var now = DateTime.Now;
            //var scheduledTime = new DateTime(now.Year, now.Month, now.Day, 08, 30, 0);
            var scheduledTime = new DateTime(now.Year, now.Month, now.Day, 8, 30, 0);

            if (now > scheduledTime)
                scheduledTime = scheduledTime.AddDays(1);

            var timeUntilFirstRun = scheduledTime - now;

            logger.Log($"Отчет по невыполненным исследованиям. Запуск запланирован на {scheduledTime:yyyy-MM-dd HH:mm:ss}");

            dailyUnexecutedTimer = new Timer(_ =>
            {
                // Даты по которым будем формировать отчет
                //DateTime dateFrom = DateTime.Today.AddDays(-1);
                //DateTime dateTo = DateTime.Today.AddDays(-1).AddHours(23).AddMinutes(59).AddSeconds(59);
                DateTime dateFrom = DateTime.Today.AddDays(-1).AddHours(8); // вчера 08:00
                DateTime dateTo = DateTime.Today.AddHours(8);               // сегодня 08:00

                logger.Log($"Вызов отчёта с датами: {dateFrom:yyyy-MM-dd HH:mm:ss} - {dateTo:yyyy-MM-dd HH:mm:ss}");

                try
                {
                    logger.Log($"Ежедневный запуск отчёта в {DateTime.Now}");
                    unexecutedReporter.GenerateReportAsync(dateFrom, dateTo);
                }
                catch (Exception ex)
                {
                    logger.Log(ex.ToString());
                }

                logger.Log($"Следующий запуск отчёта в {DateTime.Now.AddDays(1):yyyy-MM-dd HH:mm}");
            }
            , null, timeUntilFirstRun, TimeSpan.FromDays(1));
        }
        #endregion

        // еженедельный отчет
        private void ScheduleWeeklyReport()
        {
            var now = DateTime.Now;

            // Вычисляем дату и время следующего запуска
            int daysUntilTarget = ((int)boneMarrowReportDay - (int)now.DayOfWeek + 7) % 7; // вычисляет количество дней до следующего наступления целевого дня недели.
            if (daysUntilTarget == 0 && now.TimeOfDay >= boneMarrowReportTime)
                daysUntilTarget = 7; // если сегодня уже позже времени, берём следующую неделю

            var scheduledTime = now.Date.AddDays(daysUntilTarget).Add(boneMarrowReportTime); // Получаем точную дату и время следующего запуска
            var timeUntilFirstRun = scheduledTime - now; // Вычисляем интервал от текущего момента до запланированного времени
            logger.Log($"Еженедельный отчёт по пунктатам запланирован на {scheduledTime:yyyy-MM-dd HH:mm:ss}");

            weeklyTimer = new Timer(_ =>
            {
                logger.Log($"Запуск еженедельного отчёта по пунктатам в {DateTime.Now}");

                try
                {
                    // Определяем диапазон предыдущей недели: понедельник – воскресенье
                    // Находим понедельник текущей недели
                    int diff = (7 + (DateTime.Now.DayOfWeek - DayOfWeek.Monday)) % 7; // даёт количество дней, прошедших с последнего понедельника.
                    DateTime mondayThisWeek = DateTime.Now.Date.AddDays(-diff);
                    DateTime startDate = mondayThisWeek.AddDays(-7); // дата понедельника текущей недели - 7 дн - пред понедельник
                    DateTime endDate = mondayThisWeek.AddDays(-1);   // воскресенье прошлой недели (конец периода, включительно).

                    logger.Log($"Период отчёта: с {startDate:dd.MM.yyyy} по {endDate:dd.MM.yyyy}");
                    boneMarrowReporter.GenerateReportAsync(startDate, endDate);
                }
                catch(Exception ex)
                {
                    logger.Log($"Ошибка в еженедельном отчёте: {ex}");
                }

                var nextRun = DateTime.Now.Date.AddDays(7).Add(boneMarrowReportTime);
                logger.Log($"Следующий еженедельный отчёт в {nextRun:yyyy-MM-dd HH:mm}");

            }, null, timeUntilFirstRun, TimeSpan.FromDays(7)); // Timer, который будет вызывать переданную функцию каждые 7 дней
        }

        // Остановка службы
        public override async Task StopAsync(CancellationToken cancellationToken)
        {
            logger.Log("Служба формирования отчетов останавливается");
            _timer?.Dispose();
            dailyKMtimer?.Dispose();
            weeklyTimer?.Dispose();
            monthDocOrdersTimer?.Dispose();
            monthMyelogramTimer?.Dispose();
            dailyUnexecutedTimer?.Dispose();
            await base.StopAsync(cancellationToken);
        }
    }
}
