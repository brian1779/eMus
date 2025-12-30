using System;
using DocumentFormat.OpenXml.Bibliography;

namespace ESHApp.Models
{
	public class PaycomRecord
	{	
        public string? EmployeeCode { get; set; }
        public string? EmployeeName { get; set; }
        public string? InternCode { get; set; }
        public string? DOLStatus { get; set; }
        public string? GrossHours { get; set; }
        public string? Salary { get; set; }
        public string? FICA { get; set; }
        public string? NYMetroCTM { get; set; }
        public string? Match401K { get; set; }
        public Distribution? Distribution { get; set; }
    }
}