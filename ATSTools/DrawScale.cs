using System;
using System.Collections.Generic;
using System.Drawing;

using System.Text;
using ATSCommon;

using ATSGraphics;

namespace ATSTools
{
	public class DrawScale
	{
		private Color _color;

		public DrawScale(Color color)
		{
			_color = color;
		}

		/// <summary>
		/// アンカースケールの描画
		/// </summary>
		/// <param name="Gr"></param>
		/// <param name="x1"></param>
		/// <param name="y1"></param>
		/// <param name="x2"></param>
		/// <param name="y2"></param>
		/// <param name="type"></param>
		public void AncScale(ATSDraw Gr, int x1, int y1, int x2, int y2, int type)
		{
			int r = 10;
			Color col = _color;
			int d = 2, w = 5;

			if (type == 0)
			{
				Gr.Line(x1 + r, y1, x2, y1, 1, col);
				Gr.Line(x1, y1 + r, x1, y2, 1, col);
				Gr.FillCircle(x1, y2, d, col); Gr.Line(x1 - w, y2, x1 + w + 1, y2, 1, col);
				Gr.FillCircle(x2, y1, d, col); Gr.Line(x2, y1 - w, x2, y1 + w + 1, 1, col);
				Gr.Arc(x1 + r, y1 + r, r, 90, 90, 1, col);
			}
			if (type == 1)
			{
				Gr.Line(x1, y1, x2 - r, y1, 1, col);
				Gr.Line(x2, y1 + r, x2, y2, 1, col);
				Gr.FillCircle(x1, y1, d, col); Gr.Line(x1, y1 - w, x1, y1 + w + 1, 1, col);
				Gr.FillCircle(x2, y2, d, col); Gr.Line(x2 - w, y2, x2 + w + 1, y2, 1, col);
				Gr.Arc(x2 - r, y1 + r, r, 0, 90, 1, col);
			}
			if (type == 2)
			{
				Gr.Line(x1, y1, x1, y2 - r, 1, col);
				Gr.Line(x1 + r, y2, x2, y2, 1, col);
				Gr.FillCircle(x1, y1, d, col); Gr.Line(x1 - w, y1, x1 + w + 1, y1, 1, col);
				Gr.FillCircle(x2, y2, d, col); Gr.Line(x2, y2 - w, x2, y2 + w + 1, 1, col);
				Gr.Arc(x1 + r, y2 - r, r, 180, 90, 1, col);
			}
			if (type == 3)
			{
				Gr.Line(x1, y2, x2 - r, y2, 1, col);
				Gr.Line(x2, y1, x2, y2 - r, 1, col);
				Gr.FillCircle(x1, y2, d, col); Gr.Line(x1, y2 - w, x1, y2 + w + 1, 1, col);
				Gr.FillCircle(x2, y1, d, col); Gr.Line(x2 - w, y1, x2 + w + 1, y1, 1, col);
				Gr.Arc(x2 - r, y2 - r, r, 270, 90, 1, col);
			}
		}

		/// <summary>
		/// スケールの描画
		/// </summary>
		/// <param name="Gr"></param>
		/// <param name="x1"></param>
		/// <param name="y1"></param>
		/// <param name="x2"></param>
		/// <param name="y2"></param>
		public void Scale(ATSDraw Gr, int x1, int y1, int x2, int y2)
		{
			const double PI = Math.PI;
			double x, y, c;
			int w = 5;
			int dx, dy;

			x = (double)(x2 - x1); y = (double)(y2 - y1);
			c = Math.Atan2(y, x);

			dx = (int)(w * Math.Cos(c - PI / 2)); dy = (int)(w * Math.Sin(c - PI / 2));

			Gr.Line(x1, y1, x2, y2, 1, _color);
			Gr.FillCircle(x1, y1, 2, _color);
			Gr.FillCircle(x2, y2, 2, _color);
			Gr.Line(x1 + dx, y1 + dy, x1 - dx, y1 - dy, 1, _color);
			Gr.Line(x2 + dx, y2 + dy, x2 - dx, y2 - dy, 1, _color);
		}

	}
}
