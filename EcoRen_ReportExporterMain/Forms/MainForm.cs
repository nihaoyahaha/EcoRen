using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using EcoRenDatas;
using EcoReport;

namespace EcoRen_ReportExporterMain
{
	public partial class MainForm : BaseForm
	{
		private ProductInfo[] _productList;
		private string _productName;
		private enum VerificationMethod
		{
			/// <summary>
			/// csvファイルのインポートまたはエクスポート
			/// </summary>
			ImportOrExportCSVFiles,
			/// <summary>
			/// 帳票のエクスポート
			/// </summary>
			ExportEcoReport
		}
		public MainForm()
		{
			InitializeComponent();
			GlobalLog.EnsureInitialized();
		}

		private void MainForm_Load(object sender, EventArgs e)
		{
			if (GetDataFolder())
			{
				GetProductList();
				SetOperationCode(ProductCode);
			}
			else
			{
				DoInitDataFolderForm();
			}
		}

		private void DoInitDataFolderForm()
		{
			InitDataFolderForm IDF = new InitDataFolderForm();
			if (IDF.ShowDialog() == DialogResult.OK)
			{
				if (GetDataFolder())
				{
					GetProductList();
					SetOperationCode(ProductCode);
				}
				else
				{
					_productList = null;
					ErrMsg = new ErrorMessage("CM00020");
					MessageBox.Show(ErrMsg.ErrorMsg, "データフォルダの選択", MessageBoxButtons.OK, MessageBoxIcon.Warning);
				}
			}
		}

		/// <summary>
		/// 現場コードのリストを得る
		/// </summary>
		private void GetProductList()
		{
			string[] list = System.IO.Directory.GetDirectories(DataRootFolder);
			string[] get_list = new string[list.Length];
			int count;

			Array.Sort(list);

			count = 0;
			foreach (string s in list)
			{
				bool flg = false;
				string filename;
				filename = System.IO.Path.GetFileName(s);
				if (filename.Length != 6) continue;
				for (int i = 0; i < 6; i++)
				{
					char[] ch = filename.Substring(i).ToCharArray();
					if (ch[0] < '0' || ch[0] > '9')
					{
						flg = true;
						break;
					}
				}
				if (flg) continue;
				//----------------------------------------
				get_list[count++] = filename;
			}
			_productList = new ProductInfo[count];
			for (int i = 0; i < count; i++)
			{
				string filename, str;
				filename = String.Format("{0}\\{1}\\ProductInformation{1}.ini", DataRootFolder, get_list[i]);
				_productList[i] = new ProductInfo();
				_productList[i].code = get_list[i];


				if (System.IO.File.Exists(filename))
				{
					IniFileHelper.GetIniFileString("Product", "Name", "", out str, filename);
					_productList[i].name = str;
					IniFileHelper.GetIniFileString("Product", "Genecon", "", out str, filename);
					_productList[i].genecon = str;
					IniFileHelper.GetIniFileString("Product", "Subcon", "", out str, filename);
					_productList[i].subcon = str;
					IniFileHelper.GetIniFileString("Product", "Design", "", out str, filename);
					_productList[i].design = str;
				}
			}

		}

		/// <summary>
		/// 現在選択中の現場をセットする
		/// </summary>
		private void SetOperationCode(string code)
		{
			var product = _productList.FirstOrDefault(x => x.code == code);

			if (product != null)
			{
				ProductCode = code;
				_productName = product.name;
				Text = $"[{code}] 「{_productName}」 を作業中";
				var ecoRenInputs = new List<EcoRenInput>();
				bool result = ConvertAtsToEcoRenInput(code, ref ecoRenInputs);

				RefreshUctrlEcoRenInputData(ecoRenInputs);
				if (!result)
				{
					ErrMsg = new ErrorMessage("CM00009");
					MessageBox.Show(ErrMsg.ErrorMsg, "ヒント", MessageBoxButtons.OK, MessageBoxIcon.Warning);
				}
			}
			else
			{
				_productName = "";
				ProductCode = "";
				this.Text = "エコレン システム";
				RefreshUctrlEcoRenInputData(new List<EcoRenInput>());
			}
		}

		//新規作成
		private void ToolStripMenuItem_New_Click(object sender, EventArgs e)
		{
			InitDataFolderForm form = new InitDataFolderForm(InitDataFolderFormSelectedTabPage.NewProductSettings);
			form.InitDataFormProductName = _productName;
			form.InitDataFormProductCode = ProductCode;
			if (form.ShowDialog() == DialogResult.OK)
			{
				_productName = form.InitDataFormProductName;

				Text = $"[{ProductCode}] 「{_productName}」 を作業中";
				RefreshUctrlEcoRenInputData(new List<EcoRenInput>());
			}
		}

		//エコレンデータ取込
		private void ToolStripMenuItem_ReadCsv_Click(object sender, EventArgs e)
		{
			OpenFileDialog openFileDialog = new OpenFileDialog();
			openFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
			openFileDialog.Filter = "CSVファイル (*.csv)|*.csv|すべてのファイル (*.*)|*.*";
			openFileDialog.DefaultExt = "csv";
			if (openFileDialog.ShowDialog() == DialogResult.OK)
			{
				string[] title = { };
				var data = LoadCsvFile(openFileDialog.FileName,ref title);
				if (data == null || data.Count == 0)
				{
					ErrMsg = new ErrorMessage("CM00021");
					MessageBox.Show(ErrMsg.ErrorMsg, "ヒント", MessageBoxButtons.OK, MessageBoxIcon.Warning);
				}

				string message = "";
				string messageId = "";
				bool validate = ValidateInputData(VerificationMethod.ImportOrExportCSVFiles, data, ref messageId, ref message);
				if (!validate)
				{
					ErrMsg = new ErrorMessage(messageId, new string[] { message });
				}

				if (data != null && data.Count > 0)
				{
					List<EcoRenInput> ecoRenInputs = new List<EcoRenInput>();
					var uctrlEcoRenInputdata = UCtrlEcoRenInputHelper.GetPrivateFieldValue(uCtrl_EcoRenInput, "_CEcoRen");
					if (uctrlEcoRenInputdata != null && ((EcoRen)uctrlEcoRenInputdata).Datas != null)
					{
						if (((EcoRen)uctrlEcoRenInputdata).Datas.Count == 0 )
						{
							ProductCode = title[0];
							_productName = title[1];
							Text = $"[{ProductCode}] 「{_productName}」 を作業中";
						}
						ecoRenInputs.AddRange(((EcoRen)uctrlEcoRenInputdata).Datas);
					}
					ecoRenInputs.AddRange(data);
					RefreshUctrlEcoRenInputData(ecoRenInputs);
					if (validate) ErrMsg = new ErrorMessage("CM00005");
					
					MessageBox.Show(ErrMsg.ErrorMsg, "ヒント", MessageBoxButtons.OK, validate? MessageBoxIcon.Information:MessageBoxIcon.Warning);		
				}
			}
		}

		//保存
		private void ToolStripMenuItem_SaveToCsv_Click(object sender, EventArgs e)
		{
			List<EcoRenInput> ecoRenInputs = new List<EcoRenInput>();
			ValidateForCsvExport(ref ecoRenInputs);
			if (ecoRenInputs.Count == 0) return;

			SaveFileDialog saveFileDialog = new SaveFileDialog();
			saveFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
			saveFileDialog.FileName = $"{ProductCode}_{_productName}.csv";
			saveFileDialog.Filter = "CSVファイル (*.csv)|*.csv|すべてのファイル (*.*)|*.*";
			saveFileDialog.DefaultExt = "csv";
			saveFileDialog.AddExtension = true;
			if (saveFileDialog.ShowDialog() == DialogResult.OK)
			{
				bool result = ExportCsv(ecoRenInputs, saveFileDialog.FileName, $"{ProductCode},{_productName}");
				ErrMsg = new ErrorMessage(result ? "CM00006" : "CM00007");
				MessageBox.Show(ErrMsg.ErrorMsg, "ヒント", MessageBoxButtons.OK);
			}
		}

		//終了
		private void ToolStripMenuItem_End_Click(object sender, EventArgs e)
		{
			Close();
		}


		//積算toエコレン
		private void ToolStripMenuItem_SelectProduct_Click(object sender, EventArgs e)
		{
			SelectProductView PV = new SelectProductView(_productList);

			PV.Text = "現場データの選択";
			if (PV.ShowDialog() == DialogResult.OK)
			{
				SetOperationCode(PV.sProductCode);
			}
		}

		//帳票作成
		private void ToolStripMenuItem_ExportReport_Click(object sender, EventArgs e)
		{
			List<EcoRenInput> ecoRenInputs = new List<EcoRenInput>();
			if (ValidateForEcoReportExport(ref ecoRenInputs))
			{
				SaveFileDialog saveFileDialog = new SaveFileDialog();
				saveFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
				saveFileDialog.Filter = "Excel ファイル (*.xlsx)|*.xlsx";
				saveFileDialog.DefaultExt = ".xlsx";
				if (saveFileDialog.ShowDialog() == DialogResult.OK)
				{
					ExcelReportExporter excelReport = new ExcelReportExporter();
					excelReport.RawData = UCtrlEcoRenInputHelper.ConvertToEcoRenOriginal(ecoRenInputs);
					excelReport.ConstructionName = _productName;
					var result = excelReport.ExportReport(saveFileDialog.FileName);
					ErrMsg = new ErrorMessage(result ? "CM00010" : "CM00011");
					MessageBox.Show(ErrMsg.ErrorMsg, "ヒント", MessageBoxButtons.OK);
				}
			}
		}

		/// <summary>
		/// リストコントロールデータのリフレッシュ
		/// </summary>
		/// <param name="ecoRenInputs"></param>
		private void RefreshUctrlEcoRenInputData(List<EcoRenInput> ecoRenInputs)
		{
			EcoRen ecoRen = new EcoRen();
			ecoRen.Datas = ecoRenInputs;
			UCtrlEcoRenInputHelper.SetPrivateFieldValue(uCtrl_EcoRenInput, "_CEcoRen", ecoRen);
			uCtrl_EcoRenInput.Refresh();
		}

		/// <summary>
		/// AtsシステムデータをEcoRenInputデータに変換する
		/// </summary>
		/// <param name="productCode">現場コード</param>
		/// <param name="ecoRenInputs">変換後のecoRenInputデータ</param>
		/// <param name="message">メッセージのヒント</param>
		/// <returns>true:成功,false:失敗</returns>
		private bool ConvertAtsToEcoRenInput(string productCode, ref List<EcoRenInput> ecoRenInputs)
		{
			ecoRenInputs = new List<EcoRenInput>();
			string foundation = GetValue("Foundation");
			string normalFloor = GetValue("NormalFloor");
			EcoReportDataConverter.intFoundation = string.IsNullOrEmpty(foundation) ? 140 : int.Parse(foundation);
			EcoReportDataConverter.intNormalFloor = string.IsNullOrEmpty(normalFloor) ? 100 : int.Parse(normalFloor);
			return EcoReportDataConverter.GetEcoRenInputs(DataRootFolder, productCode, ref ecoRenInputs);
		}

		/// <summary>
		/// 帳票ファイルをエクスポートする前に、データの正当性を検証する
		/// </summary>
		/// <param name="ecoRenInputs">テーブルコントロールのデータソース</param>
		/// <returns>true:通過、false:不合格</returns>
		private bool ValidateForEcoReportExport(ref List<EcoRenInput> ecoRenInputs)
		{
			try
			{
				string messageId = "";
				string strColumn = "";
				var data = UCtrlEcoRenInputHelper.GetPrivateFieldValue(uCtrl_EcoRenInput, "_CEcoRen");
				if (data == null || ((EcoRen)data).Datas == null || ((EcoRen)data).Datas.Count ==0)
				{
					ErrMsg = new ErrorMessage("CM00012");
					MessageBox.Show(ErrMsg.ErrorMsg, "ヒント", MessageBoxButtons.OK, MessageBoxIcon.Warning);
					return false;
				} 
				ecoRenInputs = ((EcoRen)data).Datas;
				bool validate = ValidateInputData(VerificationMethod.ExportEcoReport, ecoRenInputs, ref messageId, ref strColumn);
				if (!validate)
				{
					ErrMsg = new ErrorMessage(messageId, new string[] { strColumn });
					if (DialogResult.Yes == MessageBox.Show(ErrMsg.ErrorMsg, "ヒント", MessageBoxButtons.YesNo, MessageBoxIcon.Question))
					{
						return true;
					}
					else
					{
						return false;
					}
				}
				return true;
			}
			catch (Exception ex)
			{
				GlobalLog.Error(ex.ToString());
				return false;
			}
		}

		/// <summary>
		/// csvファイルをエクスポートする前に、データの正当性を検証する
		/// </summary>
		/// <param name="ecoRenInputs">テーブルコントロールのデータソース</param>
		/// <returns>true:通過、false:不合格</returns>
		private bool ValidateForCsvExport(ref List<EcoRenInput> ecoRenInputs)
		{
			try
			{
				string messageId = "";
				string strColumn = "";
				var data = UCtrlEcoRenInputHelper.GetPrivateFieldValue(uCtrl_EcoRenInput, "_CEcoRen");
				if (data == null || ((EcoRen)data).Datas == null || ((EcoRen)data).Datas.Count ==0)
				{
					ErrMsg = new ErrorMessage("CM00012");
					MessageBox.Show(ErrMsg.ErrorMsg, "ヒント", MessageBoxButtons.OK, MessageBoxIcon.Warning);
					return false;
				} 
			    ecoRenInputs = ((EcoRen)data).Datas;
				bool validate = ValidateInputData(VerificationMethod.ImportOrExportCSVFiles, ecoRenInputs, ref messageId, ref strColumn);
				if (!validate)
				{
					ErrMsg = new ErrorMessage(messageId, new string[] { strColumn });
					MessageBox.Show(ErrMsg.ErrorMsg, "ヒント", MessageBoxButtons.OK, MessageBoxIcon.Warning);
					return false;
				}
				return true;
			}
			catch (Exception ex)
			{
				GlobalLog.Error(ex.ToString());
				return false;
			}
		}

		/// <summary>
		/// csvファイルのエクスポート
		/// </summary>
		/// <param name="code">現場code</param>
		/// <param name="product">現場名</param>
		private bool ExportCsv(List<EcoRenInput> data,string filePath, string strTitle)
		{
			string[] heads = new[] { "階", "リスト", "梁幅", "梁背", "Fc", "かぶり", "主筋径", "本数左上", "本数左下", "本数右上", "本数右下", "主筋鋼種", "STP本数", "STP径", "STPピッチ", "STP鋼種", "内法" };
			Func<EcoRenInput, object[]> func = x => new object[] {
						x.strFloor,//階
						x.strListName,//リスト
						x.BodyWidth ,//梁幅
						x.BodyHeight ,//梁背
						x.Fc ,//Fc
						x.Kaburi ,//かぶり
						x.mainDm ,//主筋径
						x.LeftHiCount,//本数左上
						x.LeftLowCount ,//本数左下
						x.RightHiCount ,//本数右上
						x.RightLowCount ,//本数右下
						x.mainKind ,//主筋鋼種
						x.stpCount,//STP本数
						x.stpDm,//STP径
						x.stpPitch,//STPピッチ
						x.stpKind,//STP鋼種
						x.Uchinori//内法
					};
			return CsvExporter.SaveToCsvWithFileTitle(filePath, data, heads, func, strTitle);
		}
	
		/// <summary>
		/// データソース検証
		/// </summary>
		/// <param name="method">操作タイプ</param>
		/// <param name="list">データソース</param>
		/// <param name="messageId">メッセージID</param>
		/// <param name="strColumn">列名</param>
		/// <returns></returns>
		private bool ValidateInputData(VerificationMethod method , List<EcoRenInput> list,ref string messageId, ref string strColumn )
		{
			if (list.Count(o => string.IsNullOrWhiteSpace(o.strFloor)) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00003" : "CM00001";
				strColumn = "階";
				return false;
			}
			if (list.Count(o => string.IsNullOrWhiteSpace(o.strListName)) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00003" : "CM00001";
				strColumn = "リスト";
				return false;
			}
			if (list.Count(o => o.BodyWidth == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "梁幅";
				return false;
			}
			if (list.Count(o => o.BodyHeight == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "梁背";
				return false;
			}
			if (list.Count(o => o.Fc == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "Fc";
				return false;
			}
			if (list.Count(o => o.Kaburi == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "かぶり";
				return false;
			}
			if (list.Count(o => o.mainDm == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "主筋径";
				return false;
			}
			if (list.Count(o => o.LeftHiCount == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "本数左上";
				return false;
			}
			if (list.Count(o => o.LeftLowCount == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "本数左下";
				return false;
			}
			if (list.Count(o => o.RightHiCount == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "本数右上";
				return false;
			}
			if (list.Count(o => o.RightLowCount == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "本数右下";
				return false;
			}
			if (list.Count(o => o.mainKind == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "主筋鋼種";
				return false;
			}
			if (list.Count(o => o.stpCount == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "STP本数";
				return false;
			}
			if (list.Count(o => o.stpDm == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "STP径";
				return false;
			}
			if (list.Count(o => o.stpPitch == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "STPピッチ";
				return false;
			}
			if (list.Count(o => o.stpKind == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "STP鋼種";
				return false;
			}
			if (list.Count(o => o.Uchinori == 0) > 0)
			{
				messageId = method == VerificationMethod.ExportEcoReport ? "CM00004" : "CM00002";
				strColumn = "内法";
				return false;
			}

			return true;
		}

		/// <summary>
		/// csvファイルのロード
		/// </summary>
		/// <param name="filePath">ファイルパス</param>
		/// <param name="title">フィールド名タイトル</param>
		/// <returns>ecoRenInputデータ</returns>
		private List<EcoRenInput> LoadCsvFile(string filePath,ref string[] title)
		{
			Func<string[], EcoRenInput> func = row => new EcoRenInput
			{
				strFloor = row[0],//階
				strListName = row[1],//リスト
				BodyWidth = int.Parse(row[2]),//梁幅
				BodyHeight = int.Parse(row[3]),//梁背
				Fc = double.Parse(row[4]),//Fc
				Kaburi = int.Parse(row[5]),//かぶり
				mainDm =double.Parse(row[6]),//主筋径
				LeftHiCount = int.Parse(row[7]),//本数左上
				LeftLowCount = int.Parse(row[8]),//本数左下
				RightHiCount = int.Parse(row[9]),//本数右上
				RightLowCount = int.Parse(row[10]),//本数右下
				mainKind =int.Parse(row[11]),//主筋鋼種
				stpCount =int.Parse(row[12]),//STP本数
				stpDm =double.Parse(row[13]),//STP径
				stpPitch =int.Parse(row[14]),//STPピッチ
				stpKind = int.Parse(row[15]),//STP鋼種
				Uchinori = int.Parse(row[16])//内法
			};
			return CsvExporter.LoadFromCsv(filePath, func, ref title, true, true);
		}

		//初期設定
		private void ToolStripMenuItem_InitDataFolder_Click(object sender, EventArgs e)
		{
			DoInitDataFolderForm();
		}
	}
}
