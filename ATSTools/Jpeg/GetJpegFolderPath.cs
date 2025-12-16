using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ATSTools.Jpeg
{
	/// <summary>
	/// 積算システム専用
	/// </summary>
	static public class GetJpegFolderPath
	{
		static public string GetPath()
		{
			var IniFile = $"{Application.StartupPath}\\..\\ini\\Product.ini";

			if (System.IO.File.Exists(IniFile))
			{

				var SF = new SharFunc();

				string str;
				SF.SFGetIniFileString("Data", "JpegDataFolder", "", out str, IniFile);
				return str;
			}
			else
			{
				return null;
			}
		}
	}
}
