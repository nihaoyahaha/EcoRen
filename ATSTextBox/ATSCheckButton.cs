using System;
using System.Collections.Generic;
using System.Text;
using System.Windows.Forms;
using System.ComponentModel;
using System.Drawing;

using ATSGraphics;

namespace ATSTextBox
{
	public class ATSCheckButton : CheckBox
	{
		private Color _BackColor_false, _BackColor_true, _ForeColor_false, _ForeColor_true;
		private Color BRIGHT = Color.FromArgb(180, 255, 255, 255);
		private Color SHADOW = Color.FromArgb(50, 0, 0, 0);
		private int _hosei=2;

		public ATSCheckButton()
		{
			Checked = false;
			Appearance = Appearance.Button;
			base.Size = new Size(75, 23);

			_BackColor_false = Color.FromArgb(150,180,200);
			_BackColor_true = Color.FromArgb(255,100,00);
			_ForeColor_false = Color.FromArgb(150,150,150);
			_ForeColor_true = Color.FromArgb(255, 255, 0);

		}


		protected override void OnPaint(PaintEventArgs pevent)
		{
			MyView_Main(pevent.Graphics);
		}


		private void MyView_Main(Graphics g)
		{
			ATSDraw Gr = new ATSDraw(g);
			Color back, moji;

			if (Checked)
			{
				back = _BackColor_true;
				moji = _ForeColor_true;
			}
			else
			{
				back = _BackColor_false;
				moji = _ForeColor_false;
			}

			int x1=0, y1=0, x2=this.Size.Width-1, y2=this.Size.Height-1;

			Gr.FillRect(x1, y1, x2+1, y2+1, back);

			Gr.SetFontType(this.Font.Name);
			Gr.StringAlign(1, 1);
			Gr.DrawString((x1 + x2) / 2, (y1 + y2) / 2 + _hosei, (int)this.Font.Size, moji, Text);

			if (Checked)
			{
				Gr.Line(x1, y1, x2, y1, 1, BRIGHT);
				Gr.Line(x1 + 1, y1 + 1, x2 - 1, y1 + 1, 1, BRIGHT);
				Gr.Line(x1, y1, x1, y2, 1, BRIGHT);
				Gr.Line(x1 + 1, y1 + 1, x1 + 1, y2 - 1, 1, BRIGHT);

				Gr.Line(x1, y2, x2, y2, 1, SHADOW);
				Gr.Line(x1 + 1, y2 - 1, x2 - 1, y2 - 1, 1, SHADOW);
				Gr.Line(x2, y1, x2, y2, 1, SHADOW);
				Gr.Line(x2 - 1, y1 + 1, x2 - 1, y2 - 1, 1, SHADOW);
			}
			else
			{
				Gr.Line(x1, y1, x2, y1, 1, SHADOW);
				Gr.Line(x1 + 1, y1 + 1, x2 - 1, y1 + 1, 1, SHADOW);
				Gr.Line(x1, y1, x1, y2, 1, SHADOW);
				Gr.Line(x1 + 1, y1 + 1, x1 + 1, y2 - 1, 1, SHADOW);

				Gr.Line(x1, y2, x2, y2, 1, BRIGHT);
				Gr.Line(x1 + 1, y2 - 1, x2 - 1, y2 - 1, 1, BRIGHT);
				Gr.Line(x2, y1, x2, y2, 1, BRIGHT);
				Gr.Line(x2 - 1, y1 + 1, x2 - 1, y2 - 1, 1, BRIGHT);
			}
		}

		[Category("表示")]
		public int TextHosei
		{
			get
			{
				return _hosei;
			}
			set
			{
				_hosei = value;
			}
		}



	}
}
