using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace EcoRen_ReportExporterMain
{
	public partial class InitDataFolderForm : BaseForm
	{
		public string InitDataFormProductCode
		{
			set { txt_ProductCode.Text = value; }
		}

		public string InitDataFormProductName
		{
			get { return txt_ProductName.Text.Trim(); }
			set { txt_ProductName.Text = value; }
		}

		public InitDataFolderForm(InitDataFolderFormSelectedTabPage selectedTabPage = InitDataFolderFormSelectedTabPage.FolderSettings)
		{
			InitializeComponent();
			InitTabPage(selectedTabPage);
		}

		private void InitTabPage(InitDataFolderFormSelectedTabPage tabPage)
		{
			switch (tabPage)
			{	
				case InitDataFolderFormSelectedTabPage.FolderSettings:
					{
						tabControl.TabPages.Remove(tabPage_Setting);
						tabControl.TabPages.Remove(tabPage_NewProduct);
					}
					break;
				case InitDataFolderFormSelectedTabPage.BiteSettings:
					{
						tabControl.TabPages.Remove(tabPage_Folder);
						tabControl.TabPages.Remove(tabPage_NewProduct);
						txt_Foundation.Text = GetValue("Foundation");
						txt_NormalFloor.Text = GetValue("NormalFloor");
					}
					break;
				case InitDataFolderFormSelectedTabPage.NewProductSettings:
					{
						tabControl.TabPages.Remove(tabPage_Folder);
						tabControl.TabPages.Remove(tabPage_Setting);
					}
					break;
			}
		}

		private void InitDataFolderForm_Load(object sender, EventArgs e)
		{
			txt_DataRootFolder.Text = DataRootFolder;
		}

		private void txt_DataRootFolder_TextChanged(object sender, EventArgs e)
		{
			string text = ((TextBox)sender).Text;

			if (text.IndexOf(' ') >= 0)
			{
				ErrMsg = new ErrorMessage("CM00013");
				MessageBox.Show(ErrMsg.ErrorMsg, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Information);
			}
		}

		private void button_DataRootFolder_Click(object sender, EventArgs e)
		{
			folderBrowserDialog.Description = "現場データの置かれるフォルダを選びます。";
			folderBrowserDialog.SelectedPath = txt_DataRootFolder.Text;
			folderBrowserDialog.ShowDialog();

			txt_DataRootFolder.Text = folderBrowserDialog.SelectedPath;
		}

		private void textBox_KeyPress(object sender, KeyPressEventArgs e)
		{
			if (char.IsControl(e.KeyChar))
			{
				return;
			}

			if (!char.IsDigit(e.KeyChar))
			{
				e.Handled = true;
			}
			TextBox tb = (TextBox)sender;


			string currentText = tb.Text;
			int selStart = tb.SelectionStart;
			int selLength = tb.SelectionLength;

			string newText = currentText.Remove(selStart, selLength)
									   .Insert(selStart, e.KeyChar.ToString());
			if (newText == "0")
			{
				e.Handled = true;
				return;
			}
		}

		private void button_Cancel_Click(object sender, EventArgs e)
		{
			this.DialogResult = DialogResult.Cancel;
			Close();
		}

		private void button_OK_Click(object sender, EventArgs e)
		{
			if (string.IsNullOrEmpty(txt_DataRootFolder.Text))
			{
				ErrMsg = new ErrorMessage("CM00014");
				MessageBox.Show(ErrMsg.ErrorMsg, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Information);
				return;
			}
			DataRootFolder = txt_DataRootFolder.Text;
			this.DialogResult = DialogResult.OK;
			Close();
		}

		private void btn_Settings_OK_Click(object sender, EventArgs e)
		{
			if (ValidateSettingText())
			{
				SetValue("Foundation", txt_Foundation.Text);
				SetValue("NormalFloor", txt_NormalFloor.Text);
				this.DialogResult = DialogResult.OK;
				Close();
			}
		}

		private void btn_Settings_Cancel_Click(object sender, EventArgs e)
		{
			this.DialogResult = DialogResult.Cancel;
			Close();
		}

		private bool ValidateSettingText()
		{
			if (string.IsNullOrWhiteSpace(txt_Foundation.Text.Trim()) || txt_Foundation.Text.Trim()[0] == '0')
			{
				ErrMsg = new ErrorMessage("CM00015");
				MessageBox.Show(ErrMsg.ErrorMsg, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Information);
				txt_Foundation.SelectAll();
				txt_Foundation.Focus();
				return false;
			}
			if (string.IsNullOrWhiteSpace(txt_NormalFloor.Text.Trim()) || txt_NormalFloor.Text.Trim()[0] == '0')
			{
				ErrMsg = new ErrorMessage("CM00016");
				MessageBox.Show(ErrMsg.ErrorMsg, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Information);
				txt_NormalFloor.SelectAll();
				txt_NormalFloor.Focus();
				return false;
			}
			return true;
		}

		private void btn_NewProduct_Ok_Click(object sender, EventArgs e)
		{
			if (string.IsNullOrWhiteSpace(txt_ProductCode.Text.Trim()))
			{
				ErrMsg = new ErrorMessage("CM00017");
				MessageBox.Show(ErrMsg.ErrorMsg, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Information);
				txt_ProductCode.Focus();
				return;
			}
			if (string.IsNullOrWhiteSpace(txt_ProductName.Text.Trim()))
			{
				ErrMsg = new ErrorMessage("CM00018");
				MessageBox.Show(ErrMsg.ErrorMsg, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Information);
				txt_ProductName.Focus();
				return;
			}
			ProductCode = txt_ProductCode.Text;
			DialogResult = DialogResult.OK;
			Close();
		}

		private void btn_NewProduct_Cancel_Click(object sender, EventArgs e)
		{
			DialogResult = DialogResult.Cancel;
			Close();
		}
	}

	public enum InitDataFolderFormSelectedTabPage
	{
		/// <summary>
		/// フォルダ設定
		/// </summary>
		FolderSettings,
		/// <summary>
		/// かぶり設定
		/// </summary>
		BiteSettings,
		/// <summary>
		/// 新規現場設定
		/// </summary>
		NewProductSettings,
	}
}
