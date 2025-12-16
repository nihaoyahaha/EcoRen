using System;
using System.Collections.Generic;

using System.Text;
using ATSCommon;

namespace ATSTools
{
	public class MyCollect
	{
		public void DoCollect()
		{
			GC.Collect();
			GC.WaitForPendingFinalizers();
			GC.Collect();
		}

	}
}
