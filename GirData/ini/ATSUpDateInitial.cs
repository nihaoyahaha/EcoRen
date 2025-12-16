using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace GirData.ini
{
	/// <summary>
	/// アップデートで更新される
	/// </summary>
	public class ATSUpDateInitial
	{
		public class DINCAD_Calculation_Path
		{
			public List<string> strPaths = new List<string>(); 
		}
		public DINCAD_Calculation_Path CDINCAD_Calculation_Path = new DINCAD_Calculation_Path();

		public string GetPath()
		{
			var ini = $"{Application.StartupPath}\\ATS_Config.xml";
			var path = System.IO.Path.GetFullPath(ini);
			return path;
		}

		public void DataWrite(string Filename)
		{
			var xml = new GirData.Xml.MyXml();
			var root = xml.StartXML("root");
			xml.AddComment(root, "GirData.ini.ATSUpDateInitial.cs");

			{
				var CalPath = xml.AddElement(root, "DINCAD_Calculation_Path");
				foreach (var path in CDINCAD_Calculation_Path.strPaths)
				{
					xml.AddElement(CalPath, "path", path);
				}
			}
			xml.Save(Filename);
		}

		public void DataRead(string Filename)
		{
			var xml = new GirData.Xml.MyXml();
			var root = xml.Load(Filename);

			CDINCAD_Calculation_Path.strPaths.Clear();
			{
				var CalPath = xml.ReadElement(root, "DINCAD_Calculation_Path");
				var paths = xml.ReadElements(CalPath, "path");

				foreach (var el_path in paths)
				{
					string path = el_path.InnerText;
					CDINCAD_Calculation_Path.strPaths.Add(path);
				}
			}
		}


	}
}
