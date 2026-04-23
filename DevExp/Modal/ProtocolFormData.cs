using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DevExp.Modal
{
    public class ProtocolFormData
    {
        public int Id { get; set; }
        public string FileName { get; set; }
        public string TestName { get; set; }
        public string ProductName { get; set; }
        public string MethodReference { get; set; }
        public string MethodOfAnalysis { get; set; } // rich text / HTML
        public string Observations { get; set; }
        public string ProcedureSteps { get; set; }
        public DateTime CreatedAt { get; set; }
        public DateTime UpdatedAt { get; set; }

        public ProtocolFormData()
        {
            this.Id = 0;
            this.FileName = string.Empty;
            this.TestName = string.Empty;
            this.ProductName = string.Empty;
            this.MethodReference = string.Empty;
            this.MethodOfAnalysis = string.Empty;
            this.Observations = string.Empty;
            this.ProcedureSteps = string.Empty;
            this.CreatedAt = DateTime.MinValue;
            this.UpdatedAt = DateTime.MinValue;
        }
    }
}