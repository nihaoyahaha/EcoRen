using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

using System.Diagnostics;
using ATSCommon;

namespace GirData
{
	public class DINCAD_CalculationRead
	{
		public class AnchorNobiDm
		{
			public int dm_index;
			public int Dm;
			public int value;
		}
		public List<AnchorNobiDm> AnchorNobiDms = new List<AnchorNobiDm>();

		private string _path;

		/// <summary>
		/// コンストラクタ
		/// </summary>
		public DINCAD_CalculationRead()
		{
			_path = $"{Application.StartupPath}\\Calculation.ini";
		}

		public void ReadIni()
		{
			string strD, strS, strN;
			var tool = new ATSTools.SharFunc();
			tool.SFGetIniFileString("0002", "D", "", out strD, _path);
			tool.SFGetIniFileString("0002", "S", "", out strS, _path);
			tool.SFGetIniFileString("0002", "N", "", out strN, _path);

			var RNL = new RodNameList();

			var strs = strD.Split(',').ToList();
			for (int index=0;index<strs.Count; index++)
			{
				var data = strs[index];
				var Dm = RNL.RodList[index];
				var item = new AnchorNobiDm();
				item.Dm = Dm;
				item.dm_index = index;
				if (data != "")
				{
					var nobi = Convert.ToInt32(data);
					item.value = -nobi;
				}
				else
				{
					item.value = 0;
				}
				AnchorNobiDms.Add(item);
			}
		}
	}
}
