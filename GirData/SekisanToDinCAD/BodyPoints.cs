using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Xml;


namespace GirData.SekisanToDinCAD
{
	public enum BodyTypes { Body = 0, Axis = 1 }
	public class BodyPoints
	{
		public BodyTypes BodyType = BodyTypes.Body;
		public string strName = "";
		public int position = 0;
	}

	public class BodyPointPackage
	{
		public bool DataWrite(string Filename, List<BodyPoints> Datas)
		{
			var xml = new GirData.Xml.MyXml();
			var el_root = xml.StartXML("root");

			foreach (var data in Datas)
			{
				var el_data = xml.AddElement(el_root, "body_point");
				var el = xml.AddElement(el_data, "BodyType", (int)data.BodyType);
				xml.AddAttlibute(el, "value", data.BodyType.ToString());
				xml.AddElement(el_data, "name", data.strName);
				xml.AddElement(el_data, "position", data.position);
			}

			return xml.Save(Filename);
		}

		public List<BodyPoints> DataRead(string Filename)
		{
			if (System.IO.File.Exists(Filename) == false) return null;


			var Datas = new List<BodyPoints>();

			var xml = new GirData.Xml.MyXml();
			var el_root = xml.Load(Filename);
			var el_datas=xml.ReadElements(el_root, "body_point");
			foreach (var el_data in el_datas)
			{
				var data = new BodyPoints();
				xml.ReadElement<BodyTypes>(el_data, "BodyType", ref data.BodyType);
				xml.ReadElement(el_data, "name",ref data.strName);
				xml.ReadElement(el_data, "position",ref data.position);

				Datas.Add(data);
			}

			return Datas;
		}


	}



}
