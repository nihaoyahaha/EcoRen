using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using System.Resources;

using ATSCommon;
using ATSGraphics;

namespace ATSTools
{
	public class DrawIcons
	{
		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// Wait用砂時計アイコンの描画
		/// </summary>
		/// <param name="ctrl"></param>
		public void DrawWaitIcon(Control ctrl)
		{
			Graphics g = ctrl.CreateGraphics();
			ATSDraw Gr = new ATSDraw(g);
			
			int x = ctrl.Width / 2;
			int y = ctrl.Height / 2;

			Gr.FillRect(x - 16, y - 16, x + 16, y + 16, Color.FromArgb(150, 0, 0, 0));
			Gr.DrawIcon(x - 11, y - 16, Properties.Resources.Icon_PanelWait);
			
			g.Dispose();
		}
	}
}
