using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using ATSCommon;

namespace ATSTools
{
	public partial class SaveWarningForm : Form
	{
		public string Description
		{
			set
			{
				label_Message.Text = value;
			}
		}

		public enum MyResult { Return, SaveExit, Quit }
		public MyResult Result
		{
			get
			{
				MyResult res;
				if (radioButton_Save.Checked) res = MyResult.SaveExit;
				else if (radioButton_Quit.Checked) res = MyResult.Quit;
				else res = MyResult.Return;

				return res;
			}
			set
			{
				switch (value)
				{
					default:
					case MyResult.Return: radioButton_Return.Checked = true; break;
					case MyResult.SaveExit: radioButton_Save.Checked = true; break;
					case MyResult.Quit: radioButton_Quit.Checked = true; break;
				}
			}
		}


		public SaveWarningForm()
		{
			InitializeComponent();

			radioButton_Return.Image = new MyBitmap().GetBitmap(MyBitmap.Bmp.Return);
			radioButton_Save.Image = new MyBitmap().GetBitmap(MyBitmap.Bmp.Save);
			radioButton_Quit.Image = new MyBitmap().GetBitmap(MyBitmap.Bmp.Close);
		}

		private void button_OK_Click(object sender, EventArgs e)
		{
			Close();
		}
	}
}
