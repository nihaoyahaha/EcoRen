
using EcoReport;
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

namespace EcoRen_ReportExporterMain
{
	public partial class BaseForm : Form
	{
		public BaseForm()
		{
			InitializeComponent();
		}

		private ErrorMessage _errMsg = null;
		/// <summary>
		/// エラーメッセージ
		/// </summary>
		protected ErrorMessage ErrMsg
		{
			get { return _errMsg; }
			set { _errMsg = value; }
		}

		private static string _iniFilePath;
		protected string IniFilePath
		{
			get
			{
				if (string.IsNullOrEmpty(_iniFilePath))
				{
					_iniFilePath = Path.Combine(Directory.GetCurrentDirectory(), "ini", "Product.ini");
				}
				return _iniFilePath;
			}
		}

		private static string _dataRootFolder;
		protected string DataRootFolder
		{
			get { return _dataRootFolder; }
			set
			{
				_dataRootFolder = value;
				IniFileHelper.SetIniFileString("Data", "DataRootFolder", value, _iniFilePath);
			}
		}

		private static string _productCode;
		protected string ProductCode
		{
			get { return _productCode; }
			set
			{
				_productCode = value;
				IniFileHelper.SetIniFileString("Data", "ProductCode", value, _iniFilePath);
			}
		}

		protected bool GetDataFolder()
		{
			string IniFile = IniFilePath;

			IniFileHelper.GetIniFileString("Data", "DataRootFolder", "", out _dataRootFolder, IniFile);
			IniFileHelper.GetIniFileString("Data", "ProductCode", "", out _productCode, IniFile);

			return Directory.Exists(_dataRootFolder);
		}

		private Configuration _config = ConfigurationManager.OpenExeConfiguration(ConfigurationUserLevel.None);
		protected string GetValue(string key)
		{
			ConfigurationManager.RefreshSection("appSettings");
			return ConfigurationManager.AppSettings[key] ?? "";
		}

		protected void SetValue(string key,string value)
		{
			if (string.IsNullOrEmpty(key)) return;

			var settings = _config.AppSettings.Settings;

			if (settings[key] == null)
			{
				settings.Add(key, value ?? string.Empty);
			}
			else
			{
				settings[key].Value = value ?? string.Empty;
			}

			_config.Save(ConfigurationSaveMode.Modified);
			ConfigurationManager.RefreshSection("appSettings");
		}

	}
}
