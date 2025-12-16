using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ClosedXML.Excel;
using System.IO;
using System.Windows.Forms;
using DocumentFormat.OpenXml.Wordprocessing;
using Serilog;
using DocumentFormat.OpenXml.Spreadsheet;
using EcoRenDatas;
using System.Drawing;

namespace EcoReport
{
	public class ExcelReportExporter
	{
		/// <summary>
		/// テンプレートパス
		/// </summary>
		private string _templatePath;

		/// <summary>
		/// 未処理の元のデータ
		/// </summary>
		private List<EcoRenOriginal> _rawData = new List<EcoRenOriginal>();

		/// <summary>
		/// 組あたりのテーブル数
		/// </summary>
		private int _tablesPerGroup = 3;

		/// <summary>
		/// トップスペース
		/// </summary>
		private int _topRows = 0;

		/// <summary>
		/// 表がまたがる行数
		/// </summary>
		private int _tableRowSpan = 12;

		/// <summary>
		/// 表の間隔行
		/// </summary>
		private int _rowGap = 1;

		/// <summary>
		/// 組の間隔行
		/// </summary>
		private int _groupGap = 0;

		/// <summary>
		/// 文字色
		/// </summary>
		private XLColor _fontColor = XLColor.Black;

		private ProjectConfiguration _projConfig;

		/// <summary>
		///  未処理の元のデータ
		/// </summary>
		public List<EcoRenOriginal> RawData
		{
			set { _rawData = value; }
		}

		/// <summary>
		/// 工事名称
		/// </summary>
		public string ConstructionName { get; set; }

		public ExcelReportExporter()
		{
			//ログモジュールの初期化
			GlobalLog.EnsureInitialized();
			_projConfig = GlobalLog.DeserializeProjectConfiguration();
			_templatePath = _projConfig.TemplatePath;
		}

		private int GetInt(string str)
		{
			var cs = str.ToCharArray();

			for (int i = 0; i < cs.Length; i++)
			{
				var c = cs[i];
				if (char.IsNumber(c) == false) cs[i] = ' ';
			}
			str = new string(cs);
			str.Replace(" ", "");

			var n = Convert.ToInt32(str);
			return n;
		}

		/// <summary>
		/// 帳票のエクスポート
		/// </summary>
		public bool ExportReport(string targetPath)
		{
			try
			{
				if (!File.Exists(_templatePath))
				{
					GlobalLog.Warning("テンプレートファイルが見つかりません!");
					return false;
				}
				List<EcoRenInputReport> list = CreateLegalEcoRenInputList();
				List<List<EcoRenInputReport>> grouped = list
					.Select((item, index) => new { item, index })
					.GroupBy(x => x.index / _tablesPerGroup)
					.Select(x => x.Select(o => o.item).ToList())
					.ToList();

				File.Copy(_templatePath, targetPath, true);

				using (var workbook = new XLWorkbook(targetPath))
				{
					var templateSheet = workbook.Worksheet("部材別");
					if (templateSheet == null)
					{
						GlobalLog.Warning("ターゲットテンプレート「部材別」は存在しません!");
						return false;
					}
					templateSheet = workbook.Worksheet("計算例");
					if (templateSheet == null)
					{
						GlobalLog.Warning("ターゲットテンプレート「計算例」は存在しません!");
						return false;
					}

					//計算例Sheetの作成
					if (list.Count > 0)
					{
						CreateCalculationExampleSheet(workbook, list[0]);
					}

					//部材別Sheetの作成
					CreateBuzaiSheet(workbook, grouped);

					GlobalLog.Information($"{DateTime.Now.ToString()}:エクスポート成功!");
				}

				return true;
			}
			catch (EcoRenException ex)
			{
				GlobalLog.Error(ex.ToString());
				return false;
			}
			catch (Exception ex)
			{
				GlobalLog.Error($"{DateTime.Now.ToString()}:エクスポート失敗!{ex}");
				return false;
			}
		}

		/// <summary>
		/// 部材別Sheetの作成
		/// </summary>
		/// <param name="workbook">ワークブック</param>
		/// <param name="grouped">グループ化されたデータ</param>
		/// <returns>部材別Sheet</returns>
		private void CreateBuzaiSheet(XLWorkbook workbook, List<List<EcoRenInputReport>> grouped)
		{
			var templateSheet = workbook.Worksheet("部材別");
			var targetSheet = templateSheet.CopyTo("sheet1");

			targetSheet.Clear(XLClearOptions.Contents | XLClearOptions.AllFormats);

			var pageStyle = templateSheet.Cell("Q1").Style;
			var sourceCell = templateSheet.Range("A1:B1");
			var constructionNameCellHeight = templateSheet.Row(1).Height;
			var tableGapHeight = templateSheet.Row(14).Height;
			var sourceRange = templateSheet.Range("A2:Q13");
			int groupBegin = 1 + _topRows;
			int pageNum = 0;
			foreach (var item in grouped)
			{
				sourceCell.CopyTo(targetSheet.Cell($"A{groupBegin}"));
				//工事名称
				targetSheet.Cell($"B{groupBegin}").Value = ConstructionName;
				targetSheet.Row(groupBegin).Height = constructionNameCellHeight;

				//ページ数
				var cell = targetSheet.Cell($"Q{groupBegin}");
				cell.Style.NumberFormat.Format = "@";
				targetSheet.Cell($"Q{groupBegin}").Value = $"{pageNum + 1}/{grouped.Count}";
				targetSheet.Cell($"Q{groupBegin}").Style = pageStyle;

				int index = 0;
				groupBegin++;
				int rowBegin = groupBegin;
				int startRow = 0;
				foreach (EcoRenInputReport obj in item)
				{
					startRow = index == 0
					   ? rowBegin + index * _tableRowSpan
					   : rowBegin + index * (_tableRowSpan + _rowGap);

					sourceRange.CopyTo(targetSheet.Cell($"A{startRow}"));

					for (int i = 1; i <= sourceRange.RowCount(); i++)
					{
						int sourceRowNum = sourceRange.FirstRow().RowNumber() + i - 1;
						int targetRowNum = startRow + i - 1;

						var sourceRow = templateSheet.Row(sourceRowNum);
						var targetRow = targetSheet.Row(targetRowNum);
						targetRow.Height = sourceRow.Height;
					}

					FillBuzaiSheetWithData(targetSheet, obj, startRow);
					
					targetSheet.Row(startRow + _tableRowSpan).Height = tableGapHeight;
					index++;
				}
				groupBegin = startRow + _tableRowSpan + _groupGap;
				//水平区切り文字の挿入
				targetSheet.PageSetup.AddHorizontalPageBreak(groupBegin - 1);

				pageNum++;
			}
			targetSheet.PageSetup.PrintAreas.Add($"A1:Q{groupBegin - 1}");
			workbook.Worksheets.Delete("部材別");
			targetSheet.Name = "部材別";
			workbook.Save();
		}

		/// <summary>
		/// 合法オブジェクトの作成
		/// </summary>
		/// <returns></returns>
		private List<EcoRenInputReport> CreateLegalEcoRenInputList()
		{
			List<EcoRenInputReport> list = new List<EcoRenInputReport>();
			foreach (var item in _rawData)
			{
				EcoRenInputReport ecoRenInput = new EcoRenInputReport();
				var value = GetInt(item.MainDm);
				if (!ecoRenInput.IsExistsMainDm(value))
				{
					GlobalLog.Warning($"主筋径が正しくありません。主筋径:{value}");
					continue;
				}
				ecoRenInput.mainDm = value;

				value = GetInt(item.MainKind);
				if (!ecoRenInput.IsExistsMainKind(value))
				{
					GlobalLog.Warning($"主筋強度が正しくありません。主筋強度:{value}");
					continue;
				}
				ecoRenInput.mainKind = value;

				value = GetInt(item.StpDm);
				if (!ecoRenInput.IsExistsStpDm(value))
				{
					GlobalLog.Warning($"STP径が正しくありません。STP径:{value}");
					continue;
				}
				ecoRenInput.stpDm = value;

				value = GetInt(item.StpKind);
				if (!ecoRenInput.IsExistsStpKind(value))
				{
					GlobalLog.Warning($"STP強度が正しくありません。STP強度:{value}");
					continue;
				}
				ecoRenInput.stpKind = value;

				ecoRenInput.strFloor = item.StrFloor;
				ecoRenInput.strListName = item.StrListName;

				ecoRenInput.BodyWidth = GetInt(item.BodyWidth.ToString());
				if (ecoRenInput.BodyWidth == 0)
				{
					GlobalLog.Warning("梁幅は0であってはならない");
					continue;
				}

				ecoRenInput.BodyHeight = GetInt(item.BodyHeight.ToString());
				if (ecoRenInput.BodyHeight == 0)
				{
					GlobalLog.Warning("梁背は0であってはならない");
					continue;
				}

				ecoRenInput.Fc = GetInt(item.Fc.ToString());
				if (ecoRenInput.Fc == 0)
				{
					GlobalLog.Warning("Fcは0であってはならない");
					continue;
				}

				ecoRenInput.Kaburi = GetInt(item.Kaburi.ToString());
				if (ecoRenInput.Kaburi == 0)
				{
					GlobalLog.Warning("かぶりは0であってはならない");
					continue;
				}

				ecoRenInput.LeftHiCount = GetInt(item.LeftHiCount.ToString());
				if (ecoRenInput.LeftHiCount == 0)
				{
					GlobalLog.Warning("本数左上は0であってはならない");
					continue;
				}

				ecoRenInput.LeftLowCount = GetInt(item.LeftLowCount.ToString());
				if (ecoRenInput.LeftLowCount == 0)
				{
					GlobalLog.Warning("本数左下は0であってはならない");
					continue;
				}

				ecoRenInput.RightHiCount = GetInt(item.RightHiCount.ToString());
				if (ecoRenInput.RightHiCount == 0)
				{
					GlobalLog.Warning("本数右上は0であってはならない");
					continue;
				}

				ecoRenInput.RightLowCount = GetInt(item.RightLowCount.ToString());
				if (ecoRenInput.RightLowCount == 0)
				{
					GlobalLog.Warning("本数右下は0であってはならない");
					continue;
				}

				ecoRenInput.stpCount = GetInt(item.StpCount);
				if (ecoRenInput.stpCount == 0)
				{
					GlobalLog.Warning("STP本数は0であってはならない");
					continue;
				}

				ecoRenInput.stpPitch = GetInt(item.StpPitch);
				if (ecoRenInput.stpPitch == 0)
				{
					GlobalLog.Warning("STPピッチは0であってはならない");
					continue;
				}

				ecoRenInput.Uchinori = GetInt(item.Uchinori.ToString());
				if (ecoRenInput.Uchinori == 0)
				{
					GlobalLog.Warning("内法は0であってはならない");
					continue;
				}
				list.Add(ecoRenInput);
			}
			return list;
		}

		/// <summary>
		/// データで表を埋める
		/// </summary>
		/// <param name="sheet">表の場所sheet</param>
		/// <param name="data">データソース</param>
		/// <param name="startRow">開始行</param>
		private void FillBuzaiSheetWithData(IXLWorksheet sheet, EcoRenInputReport ecoRenInput, int startRow)
		{
			//階：梁記号
			sheet.Cell($"B{startRow}").Value = string.IsNullOrWhiteSpace(ecoRenInput.strFloor) ? ecoRenInput.strFloor : ecoRenInput.strFloor + "：";
			sheet.Cell($"C{startRow}").Value = ecoRenInput.strListName;

			int lineSpacing = 2;
			#region  条件
			//b(㎜)
			sheet.Cell($"B{startRow + lineSpacing}").Value = ecoRenInput.BodyWidth;
			//D(㎜)
			sheet.Cell($"C{startRow + lineSpacing}").Value = ecoRenInput.BodyHeight;
			//d(㎜)
			sheet.Cell($"D{startRow + lineSpacing}").Value = ecoRenInput.span_d;
			//C(㎜)
			sheet.Cell($"E{startRow + lineSpacing}").Value = ecoRenInput.rangeC_C;
			//Fc(N/㎟)
			sheet.Cell($"F{startRow + lineSpacing}").Value = ecoRenInput.Fc;
			//ｌ’(㎜)
			sheet.Cell($"G{startRow + lineSpacing}").Value = ecoRenInput.Uchinori;
			//Qo 小数点以下第2位まで表示(四捨五入)
			sheet.Cell($"H{startRow + lineSpacing}").Value = RoundHalfUp(ecoRenInput.Qo, _projConfig.roundingSetting1);
			//β
			sheet.Cell($"I{startRow + lineSpacing}").Value = Math.Min(ecoRenInput.shukyoku_QSU_B, ecoRenInput.shukyoku_Qm_B);
			//上端筋
			sheet.Cell($"K{startRow + lineSpacing}").Value = $"{ecoRenInput.LeftHiCount}ー{ecoRenInput.mainDm}";
			//下端筋
			sheet.Cell($"L{startRow + lineSpacing}").Value = $"{ecoRenInput.LeftLowCount}ー{ecoRenInput.mainDm}";
			//上端筋
			sheet.Cell($"M{startRow + lineSpacing}").Value = $"{ecoRenInput.RightHiCount}ー{ecoRenInput.mainDm}";
			//下端筋
			sheet.Cell($"N{startRow + lineSpacing}").Value = $"{ecoRenInput.RightLowCount}ー{ecoRenInput.mainDm}";
			//鋼種
			sheet.Cell($"O{startRow + lineSpacing}").Value = ecoRenInput.mainKind;
			//せん断補強筋
			sheet.Cell($"P{startRow + lineSpacing}").Value = $"{ecoRenInput.stpCount}ー{ecoRenInput.stpDm}";
			sheet.Cell($"Q{startRow + lineSpacing}").Value = ecoRenInput.stpPitch;
			#endregion

			lineSpacing = 4;
			#region 無孔梁
			//Pt(%) 小数点以下第3位まで表示(四捨五入)
			sheet.Cell($"B{startRow + lineSpacing}").Value = RoundHalfUp(ecoRenInput.span_max_Pt, _projConfig.roundingSetting2);
			//Pw(%) 小数点以下第3位まで表示(四捨五入)
			sheet.Cell($"C{startRow + lineSpacing}").Value = RoundHalfUp(ecoRenInput.shukyoku_Pw * 100, _projConfig.roundingSetting2);
			//ΣMy 小数点以下第2位まで表示(四捨五入)
			sheet.Cell($"D{startRow + lineSpacing}").Value = RoundHalfUp(ecoRenInput.design_sendan_HiMy, _projConfig.roundingSetting1);
			//ΣMy/l' 小数点以下第2位まで表示(四捨五入)
			sheet.Cell($"E{startRow + lineSpacing}").Value = RoundHalfUp(ecoRenInput.design_sendan_HiMy / ecoRenInput.Uchinori, _projConfig.roundingSetting1);
			//maxMy  小数点以下第2位まで表示(四捨五入)
			sheet.Cell($"F{startRow + lineSpacing}").Value = RoundHalfUp(ecoRenInput.design_sendan_max_My, _projConfig.roundingSetting1);
			//M/Qd  小数点以下第2位まで表示(四捨五入)
			sheet.Cell($"G{startRow + lineSpacing}").Value = RoundHalfUp(ecoRenInput.design_sendan_MQd2, _projConfig.roundingSetting1);
			//uτD 小数点以下第2位まで表示(四捨五入)
			sheet.Cell($"H{startRow + lineSpacing}").Value = RoundHalfUp(ecoRenInput.shukyoku_design_sendan_tmin, _projConfig.roundingSetting1);
			//τmu 小数点以下第2位まで表示(四捨五入)
			sheet.Cell($"I{startRow + lineSpacing}").Value = RoundHalfUp(ecoRenInput.design_sendan_tmu, _projConfig.roundingSetting1);
			//uτDmin 小数点以下第2位まで表示(四捨五入)
			sheet.Cell($"J{startRow + lineSpacing}").Value = RoundHalfUp(Math.Min(ecoRenInput.design_sendan_tmu, ecoRenInput.shukyoku_design_sendan_tmin), _projConfig.roundingSetting1);
			//uτmin/β 小数点以下第2位まで表示(四捨五入)
			sheet.Cell($"K{startRow + lineSpacing}").Value = RoundHalfUp(Math.Min(ecoRenInput.design_sendan_tmu, ecoRenInput.shukyoku_design_sendan_tmin) / Math.Min(ecoRenInput.shukyoku_QSU_B, ecoRenInput.shukyoku_Qm_B), _projConfig.roundingSetting1);
			#endregion

			lineSpacing = 6;
			#region 開孔補強
			#region Φ100
			try
			{
				//S-エコレン
				sheet.Cell($"B{startRow + lineSpacing}").Value = ecoRenInput.shukyoku;
				//Pe(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"B{startRow + lineSpacing + 1}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_ePw * 100, _projConfig.roundingSetting2);
				//Ps(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"B{startRow + lineSpacing + 2}").Value = RoundHalfUp(ecoRenInput.shukyoku_S_hokyou_sPw * 100, _projConfig.roundingSetting2);
				//aPe(mm2) 小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"B{startRow + lineSpacing + 3}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_S, _projConfig.roundingSetting1);
				//uτH 小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"B{startRow + lineSpacing + 4}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utH, _projConfig.roundingSetting1);
				//uτH/uτD 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"B{startRow + lineSpacing + 5}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utHutD, _projConfig.roundingSetting2);
			}
			catch (EcoRenException ex)
			{
				SetTableColumnEmpty(sheet, "B", startRow + lineSpacing);
				GlobalLog.Warning($"{ex.Code}:{ex.strMessage}");
			}
			#endregion

			#region Φ125
			try
			{
				//S-エコレン
				sheet.Cell($"D{startRow + lineSpacing}").Value = ecoRenInput.shukyoku;
				//Pe(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"D{startRow + lineSpacing + 1}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_ePw * 100, _projConfig.roundingSetting2);
				//Ps(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"D{startRow + lineSpacing + 2}").Value = RoundHalfUp(ecoRenInput.shukyoku_S_hokyou_sPw * 100, _projConfig.roundingSetting2);
				//aPe(mm2) 小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"D{startRow + lineSpacing + 3}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_S, _projConfig.roundingSetting1);
				//uτH  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"D{startRow + lineSpacing + 4}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utH, _projConfig.roundingSetting1);
				//uτH/uτD 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"D{startRow + lineSpacing + 5}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utHutD, _projConfig.roundingSetting2);
			}
			catch (EcoRenException ex)
			{
				SetTableColumnEmpty(sheet, "D", startRow + lineSpacing);
				GlobalLog.Warning($"{ex.Code}:{ex.strMessage}");
			}
			#endregion

			#region Φ150
			try
			{
				//S-エコレン
				sheet.Cell($"F{startRow + lineSpacing}").Value = ecoRenInput.shukyoku;
				//Pe(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"F{startRow + lineSpacing + 1}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_ePw * 100, _projConfig.roundingSetting2);
				//Ps(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"F{startRow + lineSpacing + 2}").Value = RoundHalfUp(ecoRenInput.shukyoku_S_hokyou_sPw * 100, _projConfig.roundingSetting2);
				//aPe(mm2)  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"F{startRow + lineSpacing + 3}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_S, _projConfig.roundingSetting1);
				//uτH  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"F{startRow + lineSpacing + 4}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utH, _projConfig.roundingSetting1);
				//uτH/uτD 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"F{startRow + lineSpacing + 5}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utHutD, _projConfig.roundingSetting2);
			}
			catch (EcoRenException ex)
			{
				SetTableColumnEmpty(sheet, "F", startRow + lineSpacing);
				GlobalLog.Warning($"{ex.Code}:{ex.strMessage}");
			}
			#endregion

			#region Φ175
			try
			{
				//S-エコレン
				sheet.Cell($"H{startRow + lineSpacing}").Value = ecoRenInput.shukyoku;
				//Pe(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"H{startRow + lineSpacing + 1}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_ePw * 100, _projConfig.roundingSetting2);
				//Ps(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"H{startRow + lineSpacing + 2}").Value = RoundHalfUp(ecoRenInput.shukyoku_S_hokyou_sPw * 100, _projConfig.roundingSetting2);
				//aPe(mm2) 小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"H{startRow + lineSpacing + 3}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_S, _projConfig.roundingSetting1);
				//uτH  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"H{startRow + lineSpacing + 4}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utH, _projConfig.roundingSetting1);
				//uτH/uτD 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"H{startRow + lineSpacing + 5}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utHutD, _projConfig.roundingSetting2);
			}
			catch (EcoRenException ex)
			{
				SetTableColumnEmpty(sheet, "H", startRow + lineSpacing);
				GlobalLog.Warning($"{ex.Code}:{ex.strMessage}");
			}
			#endregion

			#region Φ200
			try
			{
				//S-エコレン
				sheet.Cell($"J{startRow + lineSpacing}").Value = ecoRenInput.shukyoku;
				//Pe(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"J{startRow + lineSpacing + 1}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_ePw * 100, _projConfig.roundingSetting2);
				//Ps(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"J{startRow + lineSpacing + 2}").Value = RoundHalfUp(ecoRenInput.shukyoku_S_hokyou_sPw * 100, _projConfig.roundingSetting2);
				//aPe(mm2)  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"J{startRow + lineSpacing + 3}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_S, _projConfig.roundingSetting1);
				//uτH  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"J{startRow + lineSpacing + 4}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utH, _projConfig.roundingSetting1);
				//uτH/uτD 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"J{startRow + lineSpacing + 5}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utHutD, _projConfig.roundingSetting2);
			}
			catch (EcoRenException ex)
			{
				SetTableColumnEmpty(sheet, "J", startRow + lineSpacing);
				GlobalLog.Warning($"{ex.Code}:{ex.strMessage}");
			}
			#endregion

			#region Φ250
			try
			{
				//S-エコレン
				sheet.Cell($"L{startRow + lineSpacing}").Value = ecoRenInput.shukyoku;
				//Pe(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"L{startRow + lineSpacing + 1}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_ePw * 100, _projConfig.roundingSetting2);
				//Ps(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"L{startRow + lineSpacing + 2}").Value = RoundHalfUp(ecoRenInput.shukyoku_S_hokyou_sPw * 100, _projConfig.roundingSetting2);
				//aPe(mm2)  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"L{startRow + lineSpacing + 3}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_S, _projConfig.roundingSetting1);
				//uτH  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"L{startRow + lineSpacing + 4}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utH, _projConfig.roundingSetting1);
				//uτH/uτD 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"L{startRow + lineSpacing + 5}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utHutD, _projConfig.roundingSetting2);
			}
			catch (EcoRenException ex)
			{
				SetTableColumnEmpty(sheet, "L", startRow + lineSpacing);
				GlobalLog.Warning($"{ex.Code}:{ex.strMessage}");
			}
			#endregion

			#region Φ300
			try
			{
				//S-エコレン
				sheet.Cell($"N{startRow + lineSpacing}").Value = ecoRenInput.shukyoku;
				//Pe(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"N{startRow + lineSpacing + 1}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_ePw * 100, _projConfig.roundingSetting2);
				//Ps(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"N{startRow + lineSpacing + 2}").Value = RoundHalfUp(ecoRenInput.shukyoku_S_hokyou_sPw * 100, _projConfig.roundingSetting2);
				//aPe(mm2)  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"N{startRow + lineSpacing + 3}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_S, _projConfig.roundingSetting1);
				//uτH  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"N{startRow + lineSpacing + 4}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utH, _projConfig.roundingSetting1);
				//uτH/uτD 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"N{startRow + lineSpacing + 5}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utHutD, _projConfig.roundingSetting2);
			}
			catch (EcoRenException ex)
			{
				SetTableColumnEmpty(sheet, "N", startRow + lineSpacing);
				GlobalLog.Warning($"{ex.Code}:{ex.strMessage}");
			}
			#endregion

			#region Φ350
			try
			{
				//S-エコレン
				sheet.Cell($"P{startRow + lineSpacing}").Value = ecoRenInput.shukyoku;
				//Pe(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"P{startRow + lineSpacing + 1}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_ePw * 100, _projConfig.roundingSetting2);
				//Ps(%) 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"P{startRow + lineSpacing + 2}").Value = RoundHalfUp(ecoRenInput.shukyoku_S_hokyou_sPw * 100, _projConfig.roundingSetting2);
				//aPe(mm2  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"P{startRow + lineSpacing + 3}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_S, _projConfig.roundingSetting1);
				//uτH  小数点以下第2位まで表示(四捨五入)
				sheet.Cell($"P{startRow + lineSpacing + 4}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utH, _projConfig.roundingSetting1);
				//uτH/uτD 小数点以下第3位まで表示(四捨五入)
				sheet.Cell($"P{startRow + lineSpacing + 5}").Value = RoundHalfUp(ecoRenInput.shukyoku_QSU_utHutD, _projConfig.roundingSetting2);
			}
			catch (EcoRenException ex)
			{
				SetTableColumnEmpty(sheet, "P", startRow + lineSpacing);
				GlobalLog.Warning($"{ex.Code}:{ex.strMessage}");
			}
			#endregion
			#endregion
		}

		/// <summary>
		/// カラム内容をNULLに設定
		/// </summary>
		/// <param name="sheet">sheet</param>
		/// <param name="columnChar">列文字</param>
		/// <param name="startRow">行番号</param>
		private void SetTableColumnEmpty(IXLWorksheet sheet, string columnChar, int startRow)
		{
			//S-エコレン
			sheet.Cell($"{columnChar}{startRow}").Value = string.Empty;
			//Pe
			sheet.Cell($"{columnChar}{startRow + 1}").Value = string.Empty;
			//Ps								  
			sheet.Cell($"{columnChar}{startRow + 2}").Value = string.Empty;
			//aPe(mm2)							  
			sheet.Cell($"{columnChar}{startRow + 3}").Value = string.Empty;
			//uτH								   
			sheet.Cell($"{columnChar}{startRow + 4}").Value = string.Empty;
			//uτH/uτD							  
			sheet.Cell($"{columnChar}{startRow + 5}").Value = string.Empty;
		}

		/// <summary>
		///  計算例Sheetの作成
		/// </summary>
		/// <param name="workbook">ワークブック</param>
		/// <param name="ecoRenReport">データ</param>
		private void CreateCalculationExampleSheet(XLWorkbook workbook, EcoRenInputReport ecoRenRpt)
		{
			var targetSheet = workbook.Worksheet("計算例");

			//工事名称
			targetSheet.Cell("B1").Value = ConstructionName;
			//階
			targetSheet.Cell("D2").Value = ecoRenRpt.strFloor;
			//梁記号
			targetSheet.Cell("F2").Value = ecoRenRpt.strListName;
			//開孔径φ
			targetSheet.Cell("C3").Value = ecoRenRpt.PAI;

			#region 表
			//b(㎜)
			targetSheet.Cell("A5").Value = ecoRenRpt.BodyWidth;
			//D(㎜)
			targetSheet.Cell("B5").Value = ecoRenRpt.BodyHeight;
			//d(㎜)
			targetSheet.Cell("C5").Value = ecoRenRpt.span_d;
			//dc(㎜)
			targetSheet.Cell("D5").Value = ecoRenRpt.span_dc;
			//C(㎜)
			targetSheet.Cell("E5").Value = ecoRenRpt.rangeC_C;
			//Fc(N/㎟)
			targetSheet.Cell("F5").Value = ecoRenRpt.Fc;
			//ｌ’(㎜)
			targetSheet.Cell("G5").Value = ecoRenRpt.Uchinori;
			//Q0 小数点以下第2位まで表示(四捨五入)
			targetSheet.Cell("H5").Value = RoundHalfUp(ecoRenRpt.Qo, _projConfig.roundingSetting1);
			//β
			targetSheet.Cell("I5").Value = Math.Min(ecoRenRpt.shukyoku_QSU_B, ecoRenRpt.shukyoku_Qm_B);
			//上端筋
			targetSheet.Cell("K5").Value = $"{ecoRenRpt.LeftHiCount}ー{ecoRenRpt.mainDm}";
			//下端筋
			targetSheet.Cell("L5").Value = $"{ecoRenRpt.LeftLowCount}ー{ecoRenRpt.mainDm}";
			//上端筋
			targetSheet.Cell("M5").Value = $"{ecoRenRpt.RightHiCount}ー{ecoRenRpt.mainDm}";
			//下端筋
			targetSheet.Cell("N5").Value = $"{ecoRenRpt.RightLowCount}ー{ecoRenRpt.mainDm}";
			//鋼種
			targetSheet.Cell("O5").Value = ecoRenRpt.mainKind;
			//せん断補強筋
			targetSheet.Cell("P5").Value = $"{ecoRenRpt.stpCount}ー{ecoRenRpt.stpDm}";
			targetSheet.Cell("Q5").Value = ecoRenRpt.stpPitch;
			//Pt(%) 小数点以下第3位まで表示(四捨五入)
			targetSheet.Cell("A7").Value = RoundHalfUp(ecoRenRpt.span_max_Pt, _projConfig.roundingSetting2);
			//Pw(%) 小数点以下第3位まで表示(四捨五入)
			targetSheet.Cell("B7").Value = RoundHalfUp(ecoRenRpt.shukyoku_Pw * 100, _projConfig.roundingSetting2);
			//ΣMy(小数点以下第2位まで表示(四捨五入))
			targetSheet.Cell("C7").Value = RoundHalfUp(ecoRenRpt.design_sendan_max_Qmu, _projConfig.roundingSetting1);
			//M/Qd(小数点以下第2位まで表示(四捨五入))
			targetSheet.Cell("D7").Value = RoundHalfUp(ecoRenRpt.design_sendan_MQd2, _projConfig.roundingSetting1);
			//τmu(小数点以下第2位まで表示(四捨五入))
			targetSheet.Cell("E7").Value = RoundHalfUp(ecoRenRpt.design_sendan_tmu, _projConfig.roundingSetting1);
			//uτD(小数点以下第2位まで表示(四捨五入))
			targetSheet.Cell("F7").Value = RoundHalfUp(ecoRenRpt.shukyoku_design_sendan_tmin, _projConfig.roundingSetting1);
			//uτD min(小数点以下第2位まで表示(四捨五入))
			targetSheet.Cell("G7").Value = RoundHalfUp(Math.Min(ecoRenRpt.design_sendan_tmu, ecoRenRpt.shukyoku_design_sendan_tmin), _projConfig.roundingSetting1);
			//uτD min/β(小数点以下第2位まで表示(四捨五入))
			targetSheet.Cell("H7").Value = RoundHalfUp(Math.Min(ecoRenRpt.design_sendan_tmu, ecoRenRpt.shukyoku_design_sendan_tmin) / Math.Min(ecoRenRpt.shukyoku_QSU_B, ecoRenRpt.shukyoku_Qm_B), _projConfig.roundingSetting1);
			#endregion

			#region テキスト
			//Pt=(at/(b･d))/100=(span_right_Count･span_right_S/(BodyWidth･span_d))･100=span_max_Pt  (%) 
			var cell = targetSheet.Cell("B9");
			var richText = cell.GetRichText();
			richText.ClearText()
				.AddText("Pt=(at/(b･d))/100=(")
				.AddText($"{ecoRenRpt.span_right_Count}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.span_right_S}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/(")
				.AddText($"{ecoRenRpt.BodyWidth}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.span_d}").SetFontColor(_fontColor).SetBold(true)
				.AddText("))･100=")
				//小数点以下第3位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.span_max_Pt, _projConfig.roundingSetting2)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("  (%) ");

			//Pw=aw/(b･x)=(stpCount･sendan_hokyo_S)/(BodyWidth･stpPitch)･100=shukyoku_Pw (%)
			cell = targetSheet.Cell("B10");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("Pw=aw/(b･x)=(")
				.AddText($"{ecoRenRpt.stpCount}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.sendan_hokyo_S}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")/(")
				.AddText($"{ecoRenRpt.BodyWidth}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.stpPitch}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")･100=")
				//小数点以下第3位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_Pw * 100, _projConfig.roundingSetting2)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(" (%)");

			//ΣMy=上My+下My=上(0.9･at･1.1･σy･d)+下(0.9･at･1.1･σy･d)=0.9･(span_left_at/1000)･1.1･mainKind･(span_d/1000)+0.9･(span_right_at/1000)･1.1･mainKind･(span_d/1000)=design_sendan_LowMy+design_sendan_My=design_sendan_HiMy(kN・m)
			cell = targetSheet.Cell("B11");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("ΣMy=上My+下My=上(0.9･at･1.1･σy･d)+下(0.9･at･1.1･σy･d)=0.9･(")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.span_left_at, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/1000)･1.1･")
				.AddText($"{ecoRenRpt.mainKind}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･(")
				.AddText($"{ecoRenRpt.span_d}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/1000)+0.9･(")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.span_right_at, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/1000)･1.1･")
				.AddText($"{ecoRenRpt.mainKind}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･(")
				.AddText($"{ecoRenRpt.span_d}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/1000)=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_LowMy, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("+")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_My, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_HiMy, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("(kN・m)");

			//My=MAX(design_sendan_LowMy,design_sendan_My)=design_sendan_max_My(kN･m)
			cell = targetSheet.Cell("B12");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("My=MAX(")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_LowMy, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(",")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_My, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText($")=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_max_My, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("(kN･m)");

			//M/Qd=maxMy/(Qm･d)=design_sendan_max_My/(design_sendan_max_Qmu･(span_d/1000))=design_sendan_MQd2　(1≦M/Q･ｄ≦3)
			cell = targetSheet.Cell("B13");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("M/Qd=maxMy/(Qm･d)=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_max_My, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/(")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_max_Qmu, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･(")
				.AddText($"{ecoRenRpt.span_d}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/1000))=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_MQd2, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("　(1≦M/Q･ｄ≦3)");

			//C=D/2-dc= BodyHeight-2･ span_dc=rangeC_C (㎜)
			cell = targetSheet.Cell("B14");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("C=D/2-dc= ")
				.AddText($"{ecoRenRpt.BodyHeight}").SetFontColor(_fontColor).SetBold(true)
				.AddText("-2･ ")
				.AddText($"{ecoRenRpt.span_dc}").SetFontColor(_fontColor).SetBold(true)
				.AddText("=")
				.AddText($"{ecoRenRpt.rangeC_C}").SetFontColor(_fontColor).SetBold(true)
				.AddText(" (㎜)");

			//sPw=saw/(b･C区間)=rangeC_Cst･stpCount･sendan_hokyo_S/(BodyWidth･rangeC_C)･100=shukyoku_S_hokyou_sPw  (%)
			cell = targetSheet.Cell("B15");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("sPw=saw/(b･C区間)=")
				.AddText($"{ecoRenRpt.rangeC_Cst}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.stpCount}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.sendan_hokyo_S}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/(")
				.AddText($"{ecoRenRpt.BodyWidth}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.rangeC_C}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")･100=")
				//小数点以下第3位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_S_hokyou_sPw * 100, _projConfig.roundingSetting2)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("  (%)");

			#region 設計せん断力
			//両端曲げ降伏
			//Qm=Qo＋n･ΣMy/l'=Qo+[design_sendan_a･design_sendan_HiMy/(Uchinori/1000)]=design_sendan_max_Qmu (kN)
			cell = targetSheet.Cell("B18");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("Qm=Qo＋n･ΣMy/l'=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.Qo, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("+[")
				.AddText($"{ecoRenRpt.design_sendan_a}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_HiMy, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/(")
				.AddText($"{ecoRenRpt.Uchinori}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/1000)]=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_max_Qmu, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(" (kN)");

			//両端曲げ降伏
			//τｍu=Qm/(b･j)=design_sendan_max_Qmu/(BodyWidth･span_j/1000)=design_sendan_tmu (N/㎟)
			cell = targetSheet.Cell("B19");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("τｍu=Qm/(b･j)=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_max_Qmu, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/(")
				.AddText($"{ecoRenRpt.BodyWidth}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.span_j}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/1000)=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_tmu, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(" (N/㎟)");

			//荒川min
			//QD={0.053･Pt0.23･(Fc+18)/[(M/Qd)+0.12]+0.85･(Pw･sσy)0.5}･ｂ･j={[0.053･(span_max_Pt0.23)･(Fc+18))/(design_sendan_MQd2+0.12)]+0.85･(shukyoku_Pw･stpKind)0.5}･BodyWidth･span_j/1000=shukyoku_design_sendan_Qmin (kN)
			cell = targetSheet.Cell("B21");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("Q")
				.AddText("D").VerticalAlignment = XLFontVerticalTextAlignmentValues.Subscript;
			richText
				.AddText("={0.053･Pt")
				.AddText("0.23").VerticalAlignment = XLFontVerticalTextAlignmentValues.Superscript;
			richText
				.AddText("･(Fc+18)/[(M/Qd)+0.12]+0.85･(Pw･sσy)")
				.AddText("0.5").VerticalAlignment = XLFontVerticalTextAlignmentValues.Superscript;
			richText
				.AddText("}･ｂ･j={[0.053･(")
				//小数点以下第3位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.span_max_Pt, _projConfig.roundingSetting2)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("0.23").VerticalAlignment = XLFontVerticalTextAlignmentValues.Superscript;
			richText
				.AddText(")･(")
				.AddText($"{ecoRenRpt.Fc}").SetFontColor(_fontColor).SetBold(true)
				.AddText("+18))/(")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_MQd2, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("+0.12)]+0.85･(")
				//小数点以下第5位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_Pw, _projConfig.roundingSetting3)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.stpKind}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")")
				.AddText("0.5").VerticalAlignment = XLFontVerticalTextAlignmentValues.Superscript;
			richText
				.AddText("}･")
				.AddText($"{ecoRenRpt.BodyWidth}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.span_j}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/1000=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_design_sendan_Qmin, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(" (kN)");

			//荒川min
			//uτD=QD/(ｂ･j)=shukyoku_design_sendan_Qmin/(BodyWidth･span_j/1000)=shukyoku_design_sendan_tmin (N/㎟)
			cell = targetSheet.Cell("B22");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("uτ")
				.AddText("D").VerticalAlignment = XLFontVerticalTextAlignmentValues.Subscript;
			richText
				.AddText("=Q")
				.AddText("D").VerticalAlignment = XLFontVerticalTextAlignmentValues.Subscript;
			richText
				.AddText("/(ｂ･j)=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_design_sendan_Qmin, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/(")
				.AddText($"{ecoRenRpt.BodyWidth}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.span_j}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/1000)=")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_design_sendan_tmin, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(" (N/㎟)");

			//設計せん断力
			//uτD=min(τmu、uτD)=mim (design_sendan_tmu、shukyoku_design_sendan_tmin)=min(design_sendan_tmu,shukyoku_design_sendan_tmin)
			cell = targetSheet.Cell("B24");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("uτ")
				.AddText("D").VerticalAlignment = XLFontVerticalTextAlignmentValues.Subscript;
			richText
				.AddText("=min(τmu、uτ")
				.AddText("D").VerticalAlignment = XLFontVerticalTextAlignmentValues.Subscript;
			richText
				.AddText(")=mim (")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_tmu, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("、")
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_design_sendan_tmin, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")=")
				.AddText($"{RoundHalfUp(Math.Min(ecoRenRpt.design_sendan_tmu, ecoRenRpt.shukyoku_design_sendan_tmin), _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true);

			#endregion

			#region エコレンの算出
			//        =〔{[(min(design_sendan_tmu,shukyoku_design_sendan_tmin)/min(shukyoku_QSU_B,shukyoku_Qm_B))－0.053･span_max_Pt0.23･(Fc+18)･(1-1.61･out_side_PAI/BodyHeight)/(design_sendan_MQd2+0.12)]/0.85}2-(shukyoku_S_hokyou_sPw･shukyoku_S_hokyou_wft)〕/EcoRenKind		
			cell = targetSheet.Cell("B29");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("        =〔{[(")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(Math.Min(ecoRenRpt.design_sendan_tmu, ecoRenRpt.shukyoku_design_sendan_tmin), _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/")
				.AddText($"{Math.Min(ecoRenRpt.shukyoku_QSU_B, ecoRenRpt.shukyoku_Qm_B)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")－0.053･")
				//小数点以下第3位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.span_max_Pt, _projConfig.roundingSetting2)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("0.23").VerticalAlignment = XLFontVerticalTextAlignmentValues.Superscript;
			richText
				.AddText("･(")
				.AddText($"{ecoRenRpt.Fc}").SetFontColor(_fontColor).SetBold(true)
				.AddText("+18)･(1-1.61･")
				.AddText($"{ecoRenRpt.out_side_PAI}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/")
				.AddText($"{ecoRenRpt.BodyHeight}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")/(")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_MQd2, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("+0.12)]/0.85}")
				.AddText("2").VerticalAlignment = XLFontVerticalTextAlignmentValues.Superscript;
			richText
				.AddText("-(")
				//小数点以下第5位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_S_hokyou_sPw, _projConfig.roundingSetting3)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.shukyoku_S_hokyou_wft}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")〕/")
				.AddText($"{ecoRenRpt.EcoRenKind}").SetFontColor(_fontColor).SetBold(true);

			//        =needs_danmen_shukyoku_mage/(BodyWidth*rangeC_C)
			cell = targetSheet.Cell("B30");
			richText = cell.GetRichText();
			richText.ClearText()
				//小数点以下第5位まで表示(四捨五入)
				.AddText($"        ={RoundHalfUp(ecoRenRpt.needs_danmen_shukyoku_mage / (ecoRenRpt.BodyWidth * ecoRenRpt.rangeC_C), _projConfig.roundingSetting3)}").SetFontColor(_fontColor).SetBold(true);

			//sPw=(nS･aw)/(b･c) = (rangeC_Cst･(sendan_hokyo_S･stpCount))/(BodyWidth･rangeC_C)=shukyoku_S_hokyou_sPw　（C区間St=rangeC_Cst組）
			cell = targetSheet.Cell("B32");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("sPw=(nS･aw)/(b･c) = (")
				.AddText($"{ecoRenRpt.rangeC_Cst}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･(")
				.AddText($"{ecoRenRpt.sendan_hokyo_S}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.stpCount}").SetFontColor(_fontColor).SetBold(true)
				.AddText("))/(")
				.AddText($"{ecoRenRpt.BodyWidth}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.rangeC_C}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")=")
				//小数点以下第5位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_S_hokyou_sPw, _projConfig.roundingSetting3)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("　（C区間St=")
				.AddText($"{ecoRenRpt.rangeC_Cst}").SetFontColor(_fontColor).SetBold(true)
				.AddText("組）");

			//ePa=ePw0･b･C=-0.00133･BodyWidth･rangeC_C=needs_danmen_shukyoku_mage (㎟)　　エコレンの補強必要断面積
			cell = targetSheet.Cell("B33");
			cell.Clear();
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("ePa=ePw").SetFontSize(9)
				.AddText("0").SetFontSize(9).VerticalAlignment = XLFontVerticalTextAlignmentValues.Subscript;
			richText
				.AddText("･b･C=-0.00133･").SetFontSize(9)
				.AddText($"{ecoRenRpt.BodyWidth}").SetFontColor(_fontColor).SetBold(true).SetFontSize(9)
				.AddText("･").SetFontSize(9)
				.AddText($"{ecoRenRpt.rangeC_C}").SetFontColor(_fontColor).SetBold(true).SetFontSize(9)
				.AddText("=").SetFontSize(9)
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.needs_danmen_shukyoku_mage, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true).SetFontSize(9)
				.AddText(" (㎟)　　エコレンの補強必要断面積").SetFontSize(9);

			//      =needs_danmen_shukyoku_mage(㎟) ≦shukyoku_Qm_S㎟ 　エコレン shukyoku　　OK
			cell = targetSheet.Cell("B34");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("      =")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.needs_danmen_shukyoku_mage, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("(㎟) ≦")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_Qm_S, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("㎟ 　エコレン ")
				.AddText($"{ecoRenRpt.shukyoku}").SetFontColor(_fontColor).SetBold(true)
				.AddText("　　OK");
			#endregion

			#region 開孔梁のせん断耐力
			//        =0.053･span_max_Pt0.23･(Fc+18)･(1-1.61･out_side_PAI/BodyHeight)/(design_sendan_MQd2+0.12)+0.85･(shukyoku_Qm_ePw･EcoRenKind+shukyoku_S_hokyou_sPw･shukyoku_S_hokyou_wft)0.5
			cell = targetSheet.Cell("B38");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("        =0.053･")
				//小数点以下第3位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.span_max_Pt, _projConfig.roundingSetting2)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("0.23").VerticalAlignment = XLFontVerticalTextAlignmentValues.Superscript;
			richText
				.AddText("･(")
				.AddText($"{ecoRenRpt.Fc}").SetFontColor(_fontColor).SetBold(true)
				.AddText("+18)･(1-1.61･")
				.AddText($"{ecoRenRpt.out_side_PAI}").SetFontColor(_fontColor).SetBold(true)
				.AddText("/")
				.AddText($"{ecoRenRpt.BodyHeight}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")/(")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.design_sendan_MQd2, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("+0.12)+0.85･(")
				//小数点以下第5位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_Qm_ePw, _projConfig.roundingSetting3)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.EcoRenKind}").SetFontColor(_fontColor).SetBold(true)
				.AddText("+")
				//小数点以下第5位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_S_hokyou_sPw, _projConfig.roundingSetting3)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･")
				.AddText($"{ecoRenRpt.shukyoku_S_hokyou_wft}").SetFontColor(_fontColor).SetBold(true)
				.AddText(")")
				.AddText("0.5").VerticalAlignment = XLFontVerticalTextAlignmentValues.Superscript;

			//        =shukyoku_Qm_utH(N/㎟)
			cell = targetSheet.Cell("B39");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("        =")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_Qm_utH, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("(N/㎟)");

			//uτH ≦ uτD　　shukyoku_Qm_utD ≦ shukyoku_Qm_utH　OK
			cell = targetSheet.Cell("B40");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("uτH ≦ uτ")
				.AddText("D").VerticalAlignment = XLFontVerticalTextAlignmentValues.Subscript;
			richText
				.AddText("　　")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_Qm_utD, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(" ≦ ")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_Qm_utH, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("　OK");

			//QH = uτH･ｂ･j = shukyoku_Qm_utH･BodyWidth･span_j = shukyoku_Qm_utH･BodyWidth･span_j (kN)
			cell = targetSheet.Cell("B41");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("Q").SetFontColor(XLColor.Black)
				.AddText("H").SetFontColor(XLColor.Black).VerticalAlignment = XLFontVerticalTextAlignmentValues.Subscript;
			richText
				.AddText(" = uτH･ｂ･j = ").SetFontColor(XLColor.Black)
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_Qm_utH, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･").SetFontColor(XLColor.Black)
				.AddText($"{ecoRenRpt.BodyWidth}").SetFontColor(_fontColor).SetBold(true)
				.AddText("･").SetFontColor(XLColor.Black)
				.AddText($"{ecoRenRpt.span_j}").SetFontColor(_fontColor).SetBold(true)
				.AddText(" = ").SetFontColor(XLColor.Black)
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_Qm_utH * ecoRenRpt.BodyWidth * ecoRenRpt.span_j, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(" (kN)").SetFontColor(XLColor.Black);

			//QD ≦ QH　　 min(design_sendan_tmu,shukyoku_design_sendan_tmin) ≦ shukyoku_Qm_utH･BodyWidth･span_j　OK
			cell = targetSheet.Cell("B42");
			richText = cell.GetRichText();
			richText.ClearText()
				.AddText("Q").SetFontColor(XLColor.Black)
				.AddText("D").SetFontColor(XLColor.Black).VerticalAlignment = XLFontVerticalTextAlignmentValues.Subscript;
			richText
				.AddText(" ≦ ").SetFontColor(XLColor.Black)
				.AddText("Q").SetFontColor(XLColor.Black)
				.AddText("H").SetFontColor(XLColor.Black).VerticalAlignment = XLFontVerticalTextAlignmentValues.Subscript;
			richText
				.AddText("　　 ")
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(Math.Min(ecoRenRpt.design_sendan_tmu, ecoRenRpt.shukyoku_design_sendan_tmin), _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText(" ≦ ").SetFontColor(XLColor.Black)
				//小数点以下第2位まで表示(四捨五入)
				.AddText($"{RoundHalfUp(ecoRenRpt.shukyoku_Qm_utH * ecoRenRpt.BodyWidth * ecoRenRpt.span_j, _projConfig.roundingSetting1)}").SetFontColor(_fontColor).SetBold(true)
				.AddText("　OK").SetFontColor(XLColor.Black);

			#endregion

			#endregion

			//保存時の形状非表示の問題を解決する 
			//参考:https://github.com/ClosedXML/ClosedXML/issues/1252
			using (var bitmap = new Bitmap(1, 1))
			{
				using (var stream = new MemoryStream())
				{
					bitmap.Save(stream, System.Drawing.Imaging.ImageFormat.Png);
					stream.Position = 0;
					var picture = targetSheet.AddPicture(stream)
						.MoveTo(targetSheet.Cell("BF999"));
					workbook.Save();
				}
			}
		}

		/// <summary>
		/// 数値を四捨五入し、指定した小数点以下の桁数を保持
		/// </summary>
		/// <param name="value">四捨五入する数値</param>
		/// <param name="decimals">保持された小数点以下の桁数</param>
		/// <returns>四捨五入後のdecimal値</returns>
		private static double RoundHalfUp(double value, int decimals)
		{
			decimal d = (decimal)value;
			decimal rounded = Math.Round(d, decimals, MidpointRounding.AwayFromZero);
			return (double)rounded;
		}
	}
}

