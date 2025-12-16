using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Text;
using System.Windows.Forms;

using System.IO;

namespace ATSTextBox
{
	public partial class MyPathBoxControl : UserControl
	{
		[Category("パス")]
		[Description("Pathを指定したり、取得したりします。")]
		public string Path
		{
			get
			{
				return myLetterBox_Path.Text;
			}
			set
			{
				myLetterBox_Path.Text = value;
				int len = myLetterBox_Path.Text.Length;
				myLetterBox_Path.Select(len, 0);
			}
		}
		public string Description = "フォルダを選択してください。";

		public MyPathBoxControl()
		{
			InitializeComponent();

			myLetterBox_Path.TextChanged += new EventHandler(myLetterBox_Path_TextChanged);
			button_RefFolder.Click += new EventHandler(button_RefFolder_Click);
		}


		void myLetterBox_Path_TextChanged(object sender, EventArgs e)
		{
			if (Directory.Exists(myLetterBox_Path.Text))
			{
				myLetterBox_Path.ForeColor = SystemColors.ControlText;
			}
			else
			{
				myLetterBox_Path.ForeColor = Color.Red;
			}
		}

		void button_RefFolder_Click(object sender, EventArgs e)
		{
			FolderBrowserDialog FBD = new FolderBrowserDialog();
			FBD.Description = Description;
			FBD.ShowNewFolderButton = true;
			FBD.SelectedPath = Path;
			if (FBD.ShowDialog() == DialogResult.OK)
			{
				Path = FBD.SelectedPath;
			}
		}

	
	
	}
}
