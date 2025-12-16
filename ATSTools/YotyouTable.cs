using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ATSTools
{
	public class YotyouTable
	{
		private string _Dir;

		public YotyouTable()
		{
			var list = new string[] { "YotyouTable.csv", "YotyouTable_net.csv", "YotyouTable_ttk.csv" };

			string iniDir = $"{Application.StartupPath}\\..\\ini\\table";
			string binDir = $"{Application.StartupPath}\\table";

			iniDir = System.IO.Path.GetFullPath(iniDir);
			var path1 = $"{iniDir}\\YotyouTable.csv";
			if (System.IO.File.Exists(path1))
			{
			}
			else
			{
				if(System.IO.Directory.Exists(iniDir)==false)System.IO.Directory.CreateDirectory(iniDir);
				foreach (var filename in list)
				{
					var src = $"{binDir}\\{filename}";
					var dec = $"{iniDir}\\{filename}";
					System.IO.File.Copy(src, dec, true);
				}
			}

			_Dir = iniDir;
		}

		public string getDir()
		{
			return _Dir;
		}
	}
}
