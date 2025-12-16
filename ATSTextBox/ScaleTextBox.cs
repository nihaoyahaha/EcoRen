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
	public partial class ScaleTextBox : UserControl
	{
		[Category("値")]
		[Description("テキストボックスの値")]
		public int NumValue
		{
			get
			{
				return atsTextBox_scale.NumValue;
			}
			set
			{
				atsTextBox_scale.NumValue = value;
			}
		}
	
		
		
		public ScaleTextBox()
		{
			InitializeComponent();
		}

		private void ScaleTextBox_Paint(object sender, PaintEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);
			Gr.DrawString(33, 1, 12, this.ForeColor, "mm");
		}

		private void atsTextBox_scale_Enter(object sender, EventArgs e)
		{
			atsTextBox_scale.SelectAll();
		}

		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.Enter) keyData = Keys.Tab;
			if (keyData == (Keys.Enter | Keys.Shift)) keyData = (Keys.Tab | Keys.Shift);
			
			return base.ProcessDialogKey(keyData);
		}
	}
}
