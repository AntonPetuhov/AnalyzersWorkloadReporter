using System;
using System.Collections.Generic;
using System.Text;

namespace AnalyzersWorkloadReporter
{
    public class Logger
    {
        public object locker { get; set; }
        public string analyzerPath { get; set; }

        public Logger(string analyzerPath)
        {
            this.analyzerPath = analyzerPath;
            locker = new object();
        }

        public void Log(string message)
        {
            lock (locker)
            {
                //Console.WriteLine(loggerType + " - " +gnum);
                try
                {
                    string path = analyzerPath + "\\Logs\\";
                    //Console.WriteLine($"{path}");
                    if (!Directory.Exists(path))
                    {
                        Directory.CreateDirectory(path);
                    }

                    //string filename = path + $"\\{loggerType}_" + DateTime.Now.Date.ToString().Replace('/', '_') + ".txt";
                    string filename = path + $"\\Log_" + DateTime.Now.ToShortDateString().Replace('/', '_') + ".txt";

                    if (!File.Exists(filename))
                    {
                        using (StreamWriter writer = File.CreateText(filename))
                        {
                            writer.WriteLine(DateTime.Now + ": " + message);
                        }
                    }
                    else
                    {
                        using (StreamWriter writer = File.AppendText(filename))
                        {
                            writer.WriteLine(DateTime.Now + ": " + message);
                        }
                    }
                }
                catch
                {

                }
            }
        }
    }
}
