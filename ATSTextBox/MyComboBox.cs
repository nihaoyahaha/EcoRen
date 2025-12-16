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
	public partial class MyComboBox : ComboBox
	{
		private bool _EnterDropp = true;
		[Category("値")]
		[Description("フォーカス時にドロップダウン")]
		public bool EnterDropp
		{
			get
			{
				return _EnterDropp;
			}
			set
			{
				_EnterDropp = value;
			}
		}



		public MyComboBox()
		{
			InitializeComponent();
		}



		//////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// オーナードロー
		/// </summary>
		/// <param name="e"></param>
		protected override void OnDrawItem(DrawItemEventArgs e)
		{
			int index = e.Index;
			e.DrawBackground();
			
			if (index != -1)
			{
				int x = e.Bounds.X;
				int y = e.Bounds.Y;

				ATSDraw Gr = new ATSDraw(e.Graphics);

				Gr.SetFontType(e.Font.FontFamily.Name);
				Gr.SetFontStyle(e.Font.Style);

				if (this.Enabled) Gr.DrawString(x, y, (int)e.Font.SizeInPoints, e.ForeColor, this.Items[index].ToString());
				else Gr.DrawString(x, y, (int)e.Font.SizeInPoints, SystemColors.GrayText, this.Items[index].ToString());
			}
			base.OnDrawItem(e);
		}

		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.Enter) keyData = Keys.Tab;
			if (keyData == (Keys.Enter | Keys.Shift)) keyData = Keys.Tab | Keys.Shift;
			
			return base.ProcessDialogKey(keyData);
		}

		protected override void OnEnter(EventArgs e)
		{
			if (_EnterDropp)
			{
				Point m_pos = this.PointToClient(MousePosition);

				if (this.ClientRectangle.Contains(m_pos) == false)
				{

					this.DroppedDown = true;
				}
			}
			base.OnEnter(e);
		}


	}
}
