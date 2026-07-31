using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using MimeKit;
using MailKit.Net.Smtp;
using System.Threading.Tasks;
using System.ComponentModel.DataAnnotations;
using AnalyzersWorkloadReporter;

namespace AnalyzersWorkloadReporter
{
    public class MailSender
    {
        public const string send_mail_name = "noreply";
        public const string send_mail = "noreply@fccho-moscow.ru";
        public const string send_mail_pswd = "Fsfds#13";

        //public const string send_mail_subj = "Отчет по нагрузке анализаторов";
        //public const string send_mail_text = "Отчет по нагрузке лабораторных анализаторов";

        private string send_mail_subj;
        private string send_mail_text;

        //string[] emailsTo = { "anton.petuhov@dgoi.ru", "anna.mininkova@dgoi.ru" };
        //string[] emailsTo = { "anton.petuhov@dgoi.ru" };

        string[] emailsTo;


        string file;
        // архивная папка
        string archivePath = AppDomain.CurrentDomain.BaseDirectory + @"\Archive";

        //Logger _logger = new Logger(AppDomain.CurrentDomain.BaseDirectory);
        Logger _logger;

        public MailSender(Logger logger)
        {
            _logger = logger;
        }

        public MailSender(Logger logger, string[] emails, string send_mail_subj, string send_mail_text)
        {
            _logger = logger;
            emailsTo = emails;
            this.send_mail_subj = send_mail_subj;
            this.send_mail_text = send_mail_text;
        }

        public async Task SendEmailAsync(string file)
        {
            if (File.Exists(file))
            {
                foreach (string mailTo in emailsTo) 
                {
                    _logger.Log($"Отправка файла {file} на почту {mailTo}");

                    try
                    {
                        var emailMessage = new MimeMessage();
                        emailMessage.From.Add(new MailboxAddress(send_mail_name, send_mail));
                        emailMessage.To.Add(new MailboxAddress("", mailTo));
                        emailMessage.Subject = send_mail_subj;
                        var builder = new BodyBuilder();
                        builder.TextBody = send_mail_text;
                        builder.Attachments.Add(file);
                        emailMessage.Body = builder.ToMessageBody();

                        using (var client = new SmtpClient())
                        {
                            client.Connect("mail.dgoi.ru", 25, false);
                            client.Authenticate(send_mail, send_mail_pswd);
                            client.Send(emailMessage);
                            client.Disconnect(true);
                        }
                    }
                    catch (Exception ex)
                    {
                        //Console.WriteLine($"Ошибка отправки письма: {ex.Message}");
                        _logger.Log($"Ошибка отправки письма: {ex.Message}");
                    }
                }
                
            }
            else
            {
                
            }

            if (!Directory.Exists(archivePath))
            {
                Directory.CreateDirectory(archivePath);
            }

            FileInfo fileInf = new FileInfo(file);
            // помещение файла в архивную папку
            File.Move(file, archivePath + @"\" + fileInf.Name, true);

        }
    }
}
