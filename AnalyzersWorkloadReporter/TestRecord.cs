using System;
using System.Collections.Generic;
using System.Text;

namespace AnalyzersWorkloadReporter
{
    public class TestRecord
    {
        public string RID { get; set; }
        public string TestCode { get; set; }
        public string Analyzer { get; set; }
        public DateTime ValidationDateTime { get; set; }
    }
}
