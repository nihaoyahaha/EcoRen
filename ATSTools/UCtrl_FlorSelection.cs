using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Linq;
using System.Text;
using System.Windows.Forms;

using ATSCommon;
using ATSGraphics;

namespace ATSTools
{
	public partial class UCtrl_FlorSelection : UserControl
	{
		private Flor _CFlor = null;

		public Flor.DataArray SelectedFlor
		{
			get
			{
				Flor.DataArray sf = (Flor.DataArray)listBox_Main.SelectedItem;
				return sf;
			}
			set
			{
				listBox_Main.SelectedItem = value;
			}
		}
		
		public UCtrl_FlorSelection()
		{
			InitializeComponent();

			listBox_Main.DrawItem += listBox_Main_DrawItem;
		}
		
		public void SetFlorData(Flor CFlor)
		{
			_CFlor = CFlor;

			listBox_Main.Items.Clear();
			for (int fl = CFlor.DataMax - 1; fl >= 0; fl--)
			{
				listBox_Main.Items.Add(CFlor[fl]);
			}
			if (listBox_Main.Items.Count != 0)
			{
				listBox_Main.SelectedIndex = listBox_Main.Items.Count - 1;
			}
		}

		private void listBox_Main_DrawItem(object sender, DrawItemEventArgs e)
		{
			e.DrawBackground();
			if (e.Index != -1)
			{
				var FL = (Flor.DataArray)listBox_Main.Items[e.Index];
				int x = e.Bounds.X;
				int y = e.Bounds.Y;

				ATSDraw Gr = new ATSDraw(e.Graphics);
				Gr.DrawString(x, y, (int)e.Font.SizeInPoints, e.ForeColor, FL.Name);
			}
		}

	}
}
