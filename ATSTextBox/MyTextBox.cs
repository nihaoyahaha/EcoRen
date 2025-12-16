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
	public partial class MyTextBox : TextBox
	{
		public MyTextBox()
		{
			InitializeComponent();
		}

		protected override void OnKeyPress(KeyPressEventArgs e)
		{
			if (e.KeyChar == '-') e.KeyChar = (char)0x08;

			base.OnKeyPress(e);
		}

		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.Enter) keyData = Keys.Tab;
			if (keyData == (Keys.Enter | Keys.Shift)) keyData = (Keys.Tab | Keys.Shift);

			return base.ProcessDialogKey(keyData);
		}

	}
}
