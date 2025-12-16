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
	public partial class PitchTextBox : UserControl
	{
		private int _iPitch = -1;

		public delegate void ValueChangedHandler(int value);
		[Category("オリジナルイベント")]
		[Description("値が変更になった")]
		public event ValueChangedHandler ValueChanged = null;
		[Category("オリジナルイベント")]
		[Description("値が変更になる前")]
		public event ValueChangedHandler ValueChanging = null;

		[Category("値")]
		[Description("テキストボックスの値")]
		public int NumValue
		{
			get
			{
				return atsTextBox_pitch.NumValue;
			}
			set
			{
				_iPitch = value;
				atsTextBox_pitch.NumValue = value;
			}
		}
	
		
		
		public PitchTextBox()
		{
			InitializeComponent();
			this.Validating += new CancelEventHandler(PitchTextBox_Validating);
		}

		void PitchTextBox_Validating(object sender, CancelEventArgs e)
		{
			if (NumValue < 10)
			{
				e.Cancel = true;
				ATSMessageBox.ShowInformation("10mm以上のピッチを指定して下さい。");
			}
		}

		private void PitchTextBox_Paint(object sender, PaintEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);
			Gr.DrawString(1 - 2, 1, 12, this.ForeColor, "@");
		}

		private void atsTextBox_pitch_Enter(object sender, EventArgs e)
		{
			atsTextBox_pitch.SelectAll();
		}

		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.Enter) keyData = Keys.Tab;
			if (keyData == (Keys.Enter | Keys.Shift)) keyData = (Keys.Tab | Keys.Shift);
			
			return base.ProcessDialogKey(keyData);
		}

		private void atsTextBox_pitch_TextChanged(object sender, EventArgs e)
		{
			if (ValueChanging != null) ValueChanging(_iPitch);
			_iPitch = NumValue;
			if (_iPitch < 10)
			{
				this.ForeColor = Color.Red;
				atsTextBox_pitch.ForeColor = Color.Red;
			}
			else
			{
				this.ForeColor = SystemColors.ControlText;
				atsTextBox_pitch.ForeColor = SystemColors.ControlText;
			}
	
			if (ValueChanged != null) ValueChanged(NumValue);
		}

	}
}
