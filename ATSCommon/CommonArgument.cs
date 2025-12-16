using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ATSCommon
{
	public enum AllComputeMessTypes { Phase = 0, Log = 1, Error = 2 }
	public class AllComputeEventArgs:EventArgs
	{
		public string strMessage;
		public AllComputeMessTypes MessType = AllComputeMessTypes.Phase;
	}
}
