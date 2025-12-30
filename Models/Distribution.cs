using System;
namespace ESHApp.Models
{
	public class Distribution
	{
		public string SEG { get; set; }
		public string CC { get; set; }
		public string GC { get; set; }
		public string PC { get; set; }
		public string DC { get; set; }

		public Distribution(string seg, string cc, string gc, string pc, string dc) =>
			(SEG, CC, GC, PC, DC) = (seg, cc, gc, pc, dc);	
		
	}
}

