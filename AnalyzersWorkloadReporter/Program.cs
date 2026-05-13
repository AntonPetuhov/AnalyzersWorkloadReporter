using AnalyzersWorkloadReporter;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Hosting.WindowsServices;

var builder = Host.CreateApplicationBuilder(args);

builder.Services.AddWindowsService();
builder.Services.AddHostedService<Worker>();

builder.Services.AddSingleton<MailSender>();
builder.Services.AddSingleton<Logger>(serviceProvider =>
    new Logger(AppDomain.CurrentDomain.BaseDirectory));

var host = builder.Build();
host.Run();
