using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

using System.Windows.Forms;

namespace GirData.ini
{
	/// <summary>
	/// アップデートで更新されない
	/// </summary>
	public class ATSInitial
	{
		public enum sumup_types { sum = 0, csv = 1 }

		public DINCAD_KindConv CDinCadKaindConv = new DINCAD_KindConv();
		public SumUp CSumUp = new SumUp();
		public DansaHari CDansaHari = new DansaHari();

		public string strSeoDefaultFilename = "";

		public class DINCAD_KindConv
		{
			public RodStrongs MainD = RodStrongs.D;
			public RodStrongs MainS = RodStrongs.D;
			public RodStrongs MainH = RodStrongs.D;
			public RodStrongs MainU = RodStrongs.D;

			public StirrupStrongs StirrupD = StirrupStrongs.D;
			public StirrupStrongs StirrupS = StirrupStrongs.D;
			public StirrupStrongs StirrupH = StirrupStrongs.D;
			public StirrupStrongs StirrupU = StirrupStrongs.D;

			public RodStrongs GetMainStrongs(int Strong)
			{
				switch (Strong)
				{
					default:
					case 1: return MainD;
					case 2: return MainS;
					case 3: return MainH;
					case 4: return MainU;
				}
			}
			public StirrupStrongs GetStirrupStrongs(int Strong)
			{
				switch (Strong)
				{
					default:
					case 1: return StirrupD;
					case 2: return StirrupS;
					case 3: return StirrupH;
					case 4: return StirrupU;
				}
			}
		}
		public class SumUp
		{
			public sumup_types sumup_Type = sumup_types.sum;
			public Suffix CSuffix_Gir = new Suffix();
			public Suffix CSuffix_Pil = new Suffix();
			public Suffix CSuffix_Slab = new Suffix();
			public Suffix CSuffix_Foundation = new Suffix();
			public Suffix CSuffix_FoundationPro = new Suffix();
			public Suffix CSuffix_Fukashi = new Suffix();
			public Suffix CSuffix_Wall = new Suffix();
			public Suffix CSuffix_Etc = new Suffix();
			public Suffix CSuffix_AutoSum = new Suffix();

			public class Suffix
			{
				public List<string> datas = new List<string>();
			}
		}

		public class DansaHari
		{
			public List<int> DivideList0 = new List<int>();
			public List<int> DivideList1 = new List<int>();
		}

		public string GetPath()
		{
			var ini = $"{Application.StartupPath}\\..\\ini\\ATS_Initial.xml";
			var path = System.IO.Path.GetFullPath(ini);

			return path;
		}

		public void DataWrite(string Filename)
		{
			var xml = new GirData.Xml.MyXml();
			var root = xml.StartXML("root");
			xml.AddComment(root,"GirData.ini.ATSInitial.cs");

			{
				var DinCadKaindConv = xml.AddElement(root, "DinCadKaindConv");
				var MainD = xml.AddElement(DinCadKaindConv, "MainD", (int)CDinCadKaindConv.MainD);
				var MainS = xml.AddElement(DinCadKaindConv, "MainS", (int)CDinCadKaindConv.MainS);
				var MainH = xml.AddElement(DinCadKaindConv, "MainH", (int)CDinCadKaindConv.MainH);
				var MainU = xml.AddElement(DinCadKaindConv, "MainU", (int)CDinCadKaindConv.MainU);

				var StirrupD = xml.AddElement(DinCadKaindConv, "StirrupD", (int)CDinCadKaindConv.StirrupD);
				var StirrupS = xml.AddElement(DinCadKaindConv, "StirrupS", (int)CDinCadKaindConv.StirrupS);
				var StirrupH = xml.AddElement(DinCadKaindConv, "StirrupH", (int)CDinCadKaindConv.StirrupH);
				var StirrupU = xml.AddElement(DinCadKaindConv, "StirrupU", (int)CDinCadKaindConv.StirrupU);

				xml.AddAttlibute(MainD, "value", CDinCadKaindConv.MainD.ToString());
				xml.AddAttlibute(MainS, "value", CDinCadKaindConv.MainS.ToString());
				xml.AddAttlibute(MainH, "value", CDinCadKaindConv.MainH.ToString());
				xml.AddAttlibute(MainU, "value", CDinCadKaindConv.MainU.ToString());
				xml.AddAttlibute(StirrupD, "value", CDinCadKaindConv.StirrupD.ToString());
				xml.AddAttlibute(StirrupS, "value", CDinCadKaindConv.StirrupS.ToString());
				xml.AddAttlibute(StirrupH, "value", CDinCadKaindConv.StirrupH.ToString());
				xml.AddAttlibute(StirrupU, "value", CDinCadKaindConv.StirrupU.ToString());

			}

			{
				var el_SumUp = xml.AddElement(root, "SumUp");
				var el_sumup_type = xml.AddElement(el_SumUp, "sumup_type", (int)CSumUp.sumup_Type);
				xml.AddAttlibute(el_sumup_type, "value", CSumUp.sumup_Type.ToString());

				{
					var el_sum_suffix = xml.AddElement(el_SumUp, "sum_suffix_girder");
					foreach (var str in CSumUp.CSuffix_Gir.datas)
					{
						xml.AddElement(el_sum_suffix, "suffix", str);
					}
				}
				{
					var el_sum_suffix = xml.AddElement(el_SumUp, "sum_suffix_pil");
					foreach (var str in CSumUp.CSuffix_Pil.datas)
					{
						xml.AddElement(el_sum_suffix, "suffix", str);
					}
				}
				{
					var el_sum_suffix = xml.AddElement(el_SumUp, "sum_suffix_slab");
					foreach (var str in CSumUp.CSuffix_Slab.datas)
					{
						xml.AddElement(el_sum_suffix, "suffix", str);
					}
				}
				{
					var el_sum_suffix = xml.AddElement(el_SumUp, "sum_suffix_foundation");
					foreach (var str in CSumUp.CSuffix_Foundation.datas)
					{
						xml.AddElement(el_sum_suffix, "suffix", str);
					}
				}
				{
					var el_sum_suffix = xml.AddElement(el_SumUp, "sum_suffix_foundationPro");
					foreach (var str in CSumUp.CSuffix_FoundationPro.datas)
					{
						xml.AddElement(el_sum_suffix, "suffix", str);
					}
				}
				{
					var el_sum_suffix = xml.AddElement(el_SumUp, "sum_suffix_fukashi");
					foreach (var str in CSumUp.CSuffix_Fukashi.datas)
					{
						xml.AddElement(el_sum_suffix, "suffix", str);
					}
				}
				{
					var el_sum_suffix = xml.AddElement(el_SumUp, "sum_suffix_wall");
					foreach (var str in CSumUp.CSuffix_Wall.datas)
					{
						xml.AddElement(el_sum_suffix, "suffix", str);
					}
				}
				{
					var el_sum_suffix = xml.AddElement(el_SumUp, "sum_suffix_etc");
					foreach (var str in CSumUp.CSuffix_Etc.datas)
					{
						xml.AddElement(el_sum_suffix, "suffix", str);
					}
				}
				{
					var el_sum_suffix = xml.AddElement(el_SumUp, "sum_suffix_autosum");
					foreach (var str in CSumUp.CSuffix_AutoSum.datas)
					{
						xml.AddElement(el_sum_suffix, "suffix", str);
					}
				}

			}


			{
				xml.AddElement(root, "SeoDefaultFile", strSeoDefaultFilename);
			}

			{
				var el_dansa=xml.AddElement(root, "DansaHariDivideList");
				var el_divide0=xml.AddElement(el_dansa, "DivideList0");
				foreach (var data in CDansaHari.DivideList0)
				{
					xml.AddElement(el_divide0, "data", data);
				}
				var el_divide1 = xml.AddElement(el_dansa, "DivideList1");
				foreach (var data in CDansaHari.DivideList1)
				{
					xml.AddElement(el_divide1, "data", data);
				}
			}


			xml.Save(Filename);

		}

		public void DataRead(string Filename)
		{
			var xml = new GirData.Xml.MyXml();
			var root = xml.Load(Filename);

			{
				var DinCadKaindConv = xml.ReadElement(root, "DinCadKaindConv");
				int num = 0;
				xml.ReadElement(DinCadKaindConv, "MainD", ref num); if (num != 0) CDinCadKaindConv.MainD = (RodStrongs)num;
				xml.ReadElement(DinCadKaindConv, "MainS", ref num); if (num != 0) CDinCadKaindConv.MainS = (RodStrongs)num;
				xml.ReadElement(DinCadKaindConv, "MainH", ref num); if (num != 0) CDinCadKaindConv.MainH = (RodStrongs)num;
				xml.ReadElement(DinCadKaindConv, "MainU", ref num); if (num != 0) CDinCadKaindConv.MainU = (RodStrongs)num;

				xml.ReadElement(DinCadKaindConv, "StirrupD", ref num); if (num != 0) CDinCadKaindConv.StirrupD = (StirrupStrongs)num;
				xml.ReadElement(DinCadKaindConv, "StirrupS", ref num); if (num != 0) CDinCadKaindConv.StirrupS = (StirrupStrongs)num;
				xml.ReadElement(DinCadKaindConv, "StirrupH", ref num); if (num != 0) CDinCadKaindConv.StirrupH = (StirrupStrongs)num;
				xml.ReadElement(DinCadKaindConv, "StirrupU", ref num); if (num != 0) CDinCadKaindConv.StirrupU = (StirrupStrongs)num;


			}

			{
				var el_SumUp = xml.ReadElement(root, "SumUp");
				xml.ReadElement<sumup_types>(el_SumUp, "sumup_type", ref CSumUp.sumup_Type);

				CSumUp.CSuffix_Gir.datas.Clear();
				CSumUp.CSuffix_Pil.datas.Clear();
				CSumUp.CSuffix_Slab.datas.Clear();
				CSumUp.CSuffix_Foundation.datas.Clear();
				CSumUp.CSuffix_Fukashi.datas.Clear();
				CSumUp.CSuffix_Wall.datas.Clear();
				CSumUp.CSuffix_Etc.datas.Clear();
				{

					var el_sum_suffix = xml.ReadElement(el_SumUp, "sum_suffix_girder");
					var el_sum_suffixs = xml.ReadElements(el_sum_suffix, "suffix");
					foreach (var el_data in el_sum_suffixs)
					{
						var str = el_data.InnerText;
						CSumUp.CSuffix_Gir.datas.Add(str);
					}
				}
				{
					var el_sum_suffix = xml.ReadElement(el_SumUp, "sum_suffix_pil");
					var el_sum_suffixs = xml.ReadElements(el_sum_suffix, "suffix");
					foreach (var el_data in el_sum_suffixs)
					{
						var str = el_data.InnerText;
						CSumUp.CSuffix_Pil.datas.Add(str);
					}
				}
				{
					var el_sum_suffix = xml.ReadElement(el_SumUp, "sum_suffix_slab");
					var el_sum_suffixs = xml.ReadElements(el_sum_suffix, "suffix");
					foreach (var el_data in el_sum_suffixs)
					{
						var str = el_data.InnerText;
						CSumUp.CSuffix_Slab.datas.Add(str);
					}
				}
				{
					var el_sum_suffix = xml.ReadElement(el_SumUp, "sum_suffix_foundation");
					var el_sum_suffixs = xml.ReadElements(el_sum_suffix, "suffix");
					foreach (var el_data in el_sum_suffixs)
					{
						var str = el_data.InnerText;
						CSumUp.CSuffix_Foundation.datas.Add(str);
					}
				}
				{
					var el_sum_suffix = xml.ReadElement(el_SumUp, "sum_suffix_foundationPro");
					var el_sum_suffixs = xml.ReadElements(el_sum_suffix, "suffix");
					foreach (var el_data in el_sum_suffixs)
					{
						var str = el_data.InnerText;
						CSumUp.CSuffix_FoundationPro.datas.Add(str);
					}
				}
				{
					var el_sum_suffix = xml.ReadElement(el_SumUp, "sum_suffix_fukashi");
					var el_sum_suffixs = xml.ReadElements(el_sum_suffix, "suffix");
					foreach (var el_data in el_sum_suffixs)
					{
						var str = el_data.InnerText;
						CSumUp.CSuffix_Fukashi.datas.Add(str);
					}
				}
				{
					var el_sum_suffix = xml.ReadElement(el_SumUp, "sum_suffix_wall");
					var el_sum_suffixs = xml.ReadElements(el_sum_suffix, "suffix");
					foreach (var el_data in el_sum_suffixs)
					{
						var str = el_data.InnerText;
						CSumUp.CSuffix_Wall.datas.Add(str);
					}
				}
				{
					var el_sum_suffix = xml.ReadElement(el_SumUp, "sum_suffix_etc");
					var el_sum_suffixs = xml.ReadElements(el_sum_suffix, "suffix");
					foreach (var el_data in el_sum_suffixs)
					{
						var str = el_data.InnerText;
						CSumUp.CSuffix_Etc.datas.Add(str);
					}
				}
				{
					var el_sum_suffix = xml.ReadElement(el_SumUp, "sum_suffix_autosum");
					var el_sum_suffixs = xml.ReadElements(el_sum_suffix, "suffix");
					foreach (var el_data in el_sum_suffixs)
					{
						var str = el_data.InnerText;
						CSumUp.CSuffix_AutoSum.datas.Add(str);
					}
				}

			}

			{
				xml.ReadElement(root, "SeoDefaultFile", ref strSeoDefaultFilename);
			}

			{
				var el_dansa = xml.ReadElement(root, "DansaHariDivideList");
				{
					var el_divide0 = xml.ReadElement(el_dansa, "DivideList0");
					var el_datas = xml.ReadElements(el_divide0, "data");
					CDansaHari.DivideList0.Clear();
					foreach (var el_data in el_datas)
					{
						var data = Convert.ToInt32(el_data.InnerText);
						CDansaHari.DivideList0.Add(data);
					}
				}
				{
					var el_divide1 = xml.ReadElement(el_dansa, "DivideList1");
					var el_datas = xml.ReadElements(el_divide1, "data");
					CDansaHari.DivideList1.Clear();
					foreach (var el_data in el_datas)
					{
						var data = Convert.ToInt32(el_data.InnerText);
						CDansaHari.DivideList1.Add(data);
					}
				}
			}

		}
	}
}
