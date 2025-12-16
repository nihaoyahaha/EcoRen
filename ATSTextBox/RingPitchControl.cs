using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Text;
using System.Windows.Forms;

using ATSGraphics;

namespace ATSTextBox
{
	public partial class RingPitchControl : UserControl
	{
		private int _iPitch = 0;

		public delegate void ChangeValueEventHandler(int value);
		[Category("オリジナルイベント")]
		[Description("値が変化した")]
		public event ChangeValueEventHandler ChangeValue = null;


		[Category("値")]
		[Description("ピッチ")]
		public int Pitch
		{
			get
			{
				if (_iPitch < 10) _iPitch = 10;
				return _iPitch;
			}
			set
			{
				if (_iPitch != value)
				{
					_iPitch = value;
					if (_iPitch < 10) _iPitch = 10;
					if (atsTextBox_Pitch.NumValue != _iPitch) atsTextBox_Pitch.NumValue = _iPitch;
					if (ChangeValue != null) ChangeValue(_iPitch);
				}
			}
		}

		[Category("値")]
		[Description("テキストの色")]
		public Color TextColor
		{
			get
			{
				return atsTextBox_Pitch.ForeColor;
			}
			set
			{
				atsTextBox_Pitch.ForeColor = value;
			}
		}



		public RingPitchControl()
		{
			InitializeComponent();

			atsTextBox_Pitch.Enter += new EventHandler(atsTextBox_Pitch_Enter);
		}

		void atsTextBox_Pitch_Enter(object sender, EventArgs e)
		{
			atsTextBox_Pitch.SelectAll();
		}

		private void RingPitchControl_Paint(object sender, PaintEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);
			Color LINE = Color.Black;

			if (this.Enabled == false) LINE = SystemColors.GrayText;

			Gr.DrawString(-4, 1, 12, LINE, "-@");
			Gr.LineBox(16, 0, 51, 17, 1, LINE);
		}

		private void atsTextBox_Pitch_Leave(object sender, EventArgs e)
		{
			Pitch = atsTextBox_Pitch.NumValue;
		}

		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.Enter)
			{
				keyData = Keys.Tab;
			}
			if (keyData == (Keys.Enter | Keys.Shift))
			{
				keyData = (Keys.Tab | Keys.Shift);
			}

			return base.ProcessDialogKey(keyData);
		}
	}
}
