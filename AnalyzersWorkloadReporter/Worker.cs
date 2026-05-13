namespace AnalyzersWorkloadReporter
{
    public class Worker : BackgroundService
    {
        private Logger logger;
        private Timer _timer;

        Reporter reporter;

        public Worker(Logger logger)
        {
            this.logger = logger;
            reporter = new Reporter();
        }

        protected override async Task ExecuteAsync(CancellationToken stoppingToken)
        {

            logger.Log("Служба формирования отчета по нагрузке анализаторов запущена");

            // Настраиваем расписание
            ScheduleDailyReport();
        }

        // настраиваем расписание
        private void ScheduleDailyReport()
        {
            var now = DateTime.Now;
            var scheduledTime = new DateTime(now.Year, now.Month, now.Day, 09, 00, 0);

            if (now > scheduledTime)
                scheduledTime = scheduledTime.AddDays(1);

            var timeUntilFirstRun = scheduledTime - now;

            logger.Log($"Первый запуск запланирован на {scheduledTime:yyyy-MM-dd HH:mm:ss}");

            //_timer = new Timer(_ => reporter.StartReporter(), null, timeUntilFirstRun, TimeSpan.FromDays(1));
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
        }

        // Остановка службы
        public override async Task StopAsync(CancellationToken cancellationToken)
        {
            logger.Log("Служба формирования отчета по нагрузке анализаторов останавливается");
            _timer?.Dispose();
            await base.StopAsync(cancellationToken);
        }
    }
}
