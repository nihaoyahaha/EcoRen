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
	public partial class RingNumControl : UserControl
	{
		public delegate void DataChangeEventHandler(int num);
		public event DataChangeEventHandler DataChangeEvent = null;

		[Category("値")]
		[Description("本数")]
		public int Num
		{
			get
			{
				return atsTextBox_Num.NumValue;
			}
			set
			{
				if (atsTextBox_Num.NumValue != value)
				{
					atsTextBox_Num.NumValue = value;
					if (DataChangeEvent != null) DataChangeEvent(value);
				}
			}
		}

		[Category("値")]
		[Description("テキストの色")]
		public Color TextColor
		{
			get
			{
				return atsTextBox_Num.ForeColor;
			}
			set
			{
				atsTextBox_Num.ForeColor = value;
			}
		}



		public RingNumControl()
		{
			InitializeComponent();
		}

		private void RingNumControl_Load(object sender, EventArgs e)
		{
			this.Paint += new PaintEventHandler(RingNumControl_Paint);
		}

		void RingNumControl_Paint(object sender, PaintEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);
			Color LINE = Color.Black;

			if (this.Enabled == false) LINE = SystemColors.GrayText;

			Rectangle rect = atsTextBox_Num.Bounds;
			Gr.LineBox(rect.Left-2,rect.Top-1,rect.Right+1,rect.Bottom,1,LINE);

		}

		private void atsTextBox_Num_Leave(object sender, EventArgs e)
		{
			if (DataChangeEvent != null) DataChangeEvent(Num);
		}

		private void atsTextBox_Num_Enter(object sender, EventArgs e)
		{
			atsTextBox_Num.SelectAll();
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
