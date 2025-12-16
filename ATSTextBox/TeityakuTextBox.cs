using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Text;
using System.Windows.Forms;

using ATSCommon;
using ATSGraphics;

namespace ATSTextBox
{
	public partial class TeityakuTextBox : UserControl
	{
		[Category("値")]
		[Description("テキストボックスの値")]
		public int NumValue
		{
			get
			{
				return atsTextBox_Num.NumValue;
			}
			set
			{
				atsTextBox_Num.NumValue = value;
			}
		}

		public TeityakuTextBox()
		{
			InitializeComponent();
		}

		private void TeityakuTextBox_Paint(object sender, PaintEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);
			Gr.DrawString(27 - 2, 1, 12, this.ForeColor, "d");
		}

		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.Enter) keyData = Keys.Tab;
			if (keyData == (Keys.Enter | Keys.Shift)) keyData = (Keys.Tab | Keys.Shift);
			
			return base.ProcessDialogKey(keyData);
		}

		private void atsTextBox_Num_Enter(object sender, EventArgs e)
		{
			atsTextBox_Num.SelectAll();
		}

	}
}
