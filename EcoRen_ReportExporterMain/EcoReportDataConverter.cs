using EcoRenDatas;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using EcoReport;
using ATSCommon;
using System.IO;
using System.Text.RegularExpressions;

namespace EcoRen_ReportExporterMain
{
	public class EcoReportDataConverter
	{
		public static int intFoundation = 140;
		public static int intNormalFloor = 100;
		public static bool GetEcoRenInputs(string dataRootFolder, string productCode, ref List<EcoRenInput> ecoRenInputs)
		{
			string fileName;
			var girList = new GirData.GirList();
			var girSpec = new GirData.GirSpec();
			var girBlock = new GirData.GirBlock();
			var girSpan = new GirData.GirBody();
			var flor = new Flor(c.FLOR_MAX);
			try
			{
				fileName = Path.Combine(dataRootFolder, productCode, $"GirList{productCode}.gls");
				if (!girList.ReadList(fileName))
				{
					GlobalLog.Warning($"{fileName},梁リストの読み込みに失敗しました。");
					return false;
				}

				fileName = Path.Combine(dataRootFolder, productCode, $"GirSpec{productCode}.gsp");
				if (!girSpec.ReadSpec(fileName))
				{
					GlobalLog.Warning($"{fileName},仕様の読み込みに失敗しました。");
					return false;
				}

				fileName = Path.Combine(dataRootFolder, productCode, $"FlorLevel{productCode}.flv");
				if (!flor.ReadFlor(fileName))
				{
					GlobalLog.Warning($"{fileName},フロアの読み込みに失敗しました。");
					return false;
				}
				girList.Data.Sort((p1, p2) => p1.flor.CompareTo(p2.flor));

				foreach (var item in girList.Data)
				{
					var list_index = girList.GetListIndex(item.flor, item.name, flor);
					if (list_index == -1) continue;

					var ecoRenInput = new EcoRenInput();

					//① strFloor strListName
					//階 
					ecoRenInput.strFloor = item.flor;
					//リスト名
					ecoRenInput.strListName = item.name;

					//②梁幅 BodyWidth
					ecoRenInput.BodyWidth = item.GetBodyWid();

					//③梁背 BodyHeight
					ecoRenInput.BodyHeight = item.GetBodyHi();

					//④コンクリート強度 Fc
					var index = flor.GetFlorIndex(ecoRenInput.strFloor);
					if (index != -1) ecoRenInput.Fc = flor[index].Fc;

					//⑤ Kaburi
					ecoRenInput.Kaburi = item.IsGirTypeBase() ? intFoundation : intNormalFloor;

					//⑥、⑧ Dｍ,mainKind
					Action actionGetStrong = () =>
					{
						var iCenter = item.GetConterSideIndex();
						if (iCenter != -1)
						{
							var center = item.Side[iCenter];
							var rods = center.Rod.Take(center.RodMax).ToList();
							var rod = rods.Find(r => r.cat == GirData.RodCategorys.Uwa || r.cat == GirData.RodCategorys.Shita);
							if (rod != null)
							{
								var dm = rod.Dm;//径
								var st = rod.st;//種別

								ecoRenInput.mainDm = dm;

								var rnl = new RodNameList();
								var rod_index = rnl.GetRodIndex(dm);
								if (rod_index != -1)
								{
									ecoRenInput.mainKind = girSpec.GetStrong(rod_index, st);
								}
							}
						}
					};
					actionGetStrong();

					//⑦ LeftHiCount,RightHiCount,LeftLowCount,RightLowCount
					//各断面での上筋の最大本数
					int intUp = GetSideMaxUpRodNum(item);
					//各断面での下筋の最大本数
					int intLow = GetSideMaxDownRodNum(item);
					ecoRenInput.LeftHiCount = intUp;
					ecoRenInput.RightHiCount = intUp;
					ecoRenInput.LeftLowCount = intLow;
					ecoRenInput.RightLowCount = intLow;

					//⑨、⑩、⑪ stpCount,stpDm,stpPitch,stpStrong
					Action actionGetStpInfo = () =>
					{
						var iCenter = item.GetConterSideIndex();
						if (iCenter != -1)
						{
							var cside = item.Side[iCenter];
							var stpDm = cside.StrDm;//径
							ecoRenInput.stpDm = stpDm;

							var stpPitch = cside.StrPitch;// ピッチ
							ecoRenInput.stpPitch = stpPitch;

							ecoRenInput.stpKind = cside.StrStrong;

							var nakagos_All = cside.Nakago.Take(cside.NakagoMax).ToList();
							var nakagos = nakagos_All.FindAll(r => r.Dm == stpDm && r.Pitch == stpPitch);

							var na1s = nakagos.FindAll(r => r.rodlistmax < 4);//１本もの
							var na2s = nakagos.FindAll(r => r.rodlistmax >= 4);//閉鎖型は２本でカウント

							var stpCount = na1s.Count + na2s.Count * 2 + 2;//本数
							ecoRenInput.stpCount = stpCount;
							var rnl = new RodNameList();
							var rod_index = rnl.GetRodIndex(stpDm);
							if (rod_index != -1)
							{
								var rods = cside.Rod.Take(cside.RodMax).ToList();
								var rod = rods.Find(r => r.cat == GirData.RodCategorys.Uwa || r.cat == GirData.RodCategorys.Shita);
								if (rod != null)
								{
									var st = rod.st; //種別
									ecoRenInput.stpKind = girSpec.GetStrong(rod_index, st);
								}

							}
						}
					};
					actionGetStpInfo();

					//⑫スパンの内法 Uchinori
					if (!girBlock.Data.Any(x => x.FlorName == item.flor))
					{
						fileName = Path.Combine(dataRootFolder, productCode, $"Block{productCode}_{item.flor}.blk");
						if (!girBlock.DataRead(fileName))
						{
							GlobalLog.Warning($"{fileName},{item.flor}階のBlock読み取りに失敗しました。");
							return false;
						}
					}

					if (!girSpan.Data.Any(x => x.FlorName == item.flor))
					{
						fileName = Path.Combine(dataRootFolder, productCode, $"Span{productCode}_{item.flor}.spn");
						if (!girSpan.DataRead(fileName))
						{
							GlobalLog.Warning($"{fileName},{item.flor}階の躯体読み取りに失敗しました。");
							return false;
						}
					}
					int uchinori = 0;
					if (!TryGetMinUchinori(girBlock, girSpan, ecoRenInput.strListName, ref uchinori))
					{
						continue;
					}
					ecoRenInput.Uchinori = uchinori;
					ecoRenInputs.Add(ecoRenInput);
				}

				var sortedData = ecoRenInputs
					.OrderBy(x => GetFlorNumber(x.strFloor) ?? int.MaxValue)
					.ThenBy(x => x.strListName)
					.ToList();

				ecoRenInputs = sortedData;
			}
			catch (Exception ex)
			{
				GlobalLog.Error($"ATSSystemデータ変換中にエラーが発生しました！{ex.ToString()}");
				return false;
			}
			GlobalLog.Information($"ATSSystemの現場[{productCode}]データ変換に成功！");
			return true;
		}

		private static int? GetFlorNumber(string flor)
		{
			var match = Regex.Match(flor.TrimStart(), @"^-?\d+");
			if (match.Success && int.TryParse(match.Value, out int n))
				return n;
			return null;
		}

		/// <summary>
		/// 最小内法を計算し、キャッシュに入れる
		/// </summary>
		/// <param name="girBlock">その階のBlockデータ</param>
		/// <param name="girSpan">その階のSpanデータ</param>
		/// <param name="listName">梁リスト</param>
		/// <param name="uchinori">内法</param>
		/// <returns>true:正常,false:非正常なデータ、破棄</returns>
		private static bool TryGetMinUchinori(GirData.GirBlock girBlock, GirData.GirBody girSpan, string listName,ref int uchinori)
		{
			var spanList = new List<GirData.GirBody.DataArray>();
			foreach (var bl in girBlock.Data)
			{
				var spans = bl.GetSpanList(girSpan);
				spanList.AddRange(spans);
			}
			var targets = spanList.FindAll(s => s.ListName == listName);
			if (targets.Count == 0) return false;
			uchinori = targets.Min(s => s.length);
			return true;
		}

		/// <summary>
		/// 各断面での上筋の最大本数
		/// <paramref name="data">梁リストData</paramref>
		/// </summary>
		private static int GetSideMaxUpRodNum(GirData.GirList.DataArray data)
		{
			int rodMax = data.Side[0].RodMax;
			int beginUpRodNum = data.Side[0].Rod.Take(rodMax).ToList().Count(x => x.cat == GirData.RodCategorys.Uwa);

			rodMax = data.Side[1].RodMax;
			int centerUpRodNum = data.Side[1].Rod.Take(rodMax).ToList().Count(x => x.cat == GirData.RodCategorys.Uwa);

			rodMax = data.Side[2].RodMax;
			int endUpRodNum = data.Side[2].Rod.Take(rodMax).ToList().Count(x => x.cat == GirData.RodCategorys.Uwa);
			return Math.Max(beginUpRodNum, Math.Max(centerUpRodNum, endUpRodNum));
		}

		/// <summary>
		/// 各断面での下筋の最大本数
		/// <paramref name="data">梁リストData</paramref>
		/// </summary>
		private static int GetSideMaxDownRodNum(GirData.GirList.DataArray data)
		{
			int rodMax = data.Side[0].RodMax;
			int beginDownRodNum = data.Side[0].Rod.Take(rodMax).ToList().Count(x => x.cat == GirData.RodCategorys.Shita);

			rodMax = data.Side[1].RodMax;
			int centerDownRodNum = data.Side[1].Rod.Take(rodMax).ToList().Count(x => x.cat == GirData.RodCategorys.Shita);

			rodMax = data.Side[2].RodMax;
			int endDownRodNum = data.Side[2].Rod.Take(rodMax).ToList().Count(x => x.cat == GirData.RodCategorys.Shita);
			return Math.Max(beginDownRodNum, Math.Max(centerDownRodNum, endDownRodNum));
		}

	}
}
