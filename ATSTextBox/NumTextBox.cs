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
	public partial class NumTextBox : UserControl
	{
		private int _iNumber;

		public delegate void ValueChangedHander(int value);
		[Category("オリジナルイベント")]
		[Description("値が変更された")]
		public event ValueChangedHander ValueChange = null;
		[Category("オリジナルイベント")]
		[Description("値が変更される前")]
		public event ValueChangedHander ValueChanging = null;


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
				_iNumber = value;
			}
		}


		public NumTextBox()
		{
			InitializeComponent();
		}

		private void NumTextBox_Paint(object sender, PaintEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);
			Gr.Line(18, 8, 26, 8, 1, Color.Black);
		}

		private void atsTextBox_Num_Enter(object sender, EventArgs e)
		{
			atsTextBox_Num.SelectAll();
		}

		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.Enter) keyData = Keys.Tab;
			if (keyData == (Keys.Enter|Keys.Shift)) keyData = (Keys.Tab|Keys.Shift);
			
			return base.ProcessDialogKey(keyData);
		}

		private void atsTextBox_Num_TextChanged(object sender, EventArgs e)
		{
			if (ValueChanging != null) ValueChanging(_iNumber);
			_iNumber = atsTextBox_Num.NumValue;
			if (ValueChange != null) ValueChange(_iNumber);
		}
	}
}
