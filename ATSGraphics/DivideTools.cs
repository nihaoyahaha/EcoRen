using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Drawing;
using ATSCommon;

namespace ATSGraphics
{
	public class DivideTools
	{
		public Rectangle DivListRectAll;
		public Rectangle[] DivListRect;

		public DivideTools(int max)
		{
			DivListRect = new Rectangle[max];
		}


		public void DispDivideList(ATSDraw Gr, int dmx, int dmy, string[] list, int index)
		{
			Color BACK, BACK_NORMAL = Color.FromArgb(0, 100, 150), BACK_SEL = Color.FromArgb(255, 0, 0), LINE = Color.FromArgb(200, 200, 200);
			Color MOJI, MOJI_NORMAL = Color.FromArgb(255, 255, 0), MOJI_SEL = Color.FromArgb(255, 255, 255);
			int s, size = 12, size_sel = 20;
			int w, wid = 18, wid_sel = 30, dist = 3;
			int l, len = 50, len_sel = 70;
			int offset = 2;

			int max = list.Length;

					int xx1, xx2, x1, x2, y1, y2;
			xx1 = dmx; x2 = xx1 + len_sel; xx2 = x2 - len;
			y1 = dmy; y2 = 0;
			for (int i = 0; i < max; i++)
			{
				if (i == index)
				{
					w = wid_sel; l = len_sel; x1 = xx1; s = size_sel;
					BACK = BACK_SEL; MOJI = MOJI_SEL;
					offset = 3;
				}
				else
				{
					w = wid; l = len; x1 = xx2; s = size;
					BACK = BACK_NORMAL; MOJI = MOJI_NORMAL;
					offset = 2;
				}
				y2 = y1 + w;
				Gr.FillRect(x1, y1, x2, y2, BACK);

				Gr.Box(x1, y1, x2, y2, 1, LINE);
				DivListRect[i] = Rectangle.FromLTRB(x1, y1, x2, y2);

				Gr.StringAlign(2, 1);
				Gr.DrawString(x2 - 5, (y1 + y2) / 2 + offset, s, MOJI, list[i]);

				//-------------------------------
				y1 = y2 + dist;
			}
			DivListRectAll = Rectangle.FromLTRB(dmx, dmy, x2, y2);


		}

		public void Draw_ScaleDist(ATSDraw Gr, int xx1, int yy1, int xx2, int yy2, int Dir, int mode)
		{
			Draw_ScaleDist(Gr, xx1, yy1, xx2, yy2, Dir, false, mode);
		}

		public void Draw_ScaleDist(ATSDraw Gr, int xx1, int yy1, int xx2, int yy2, int Dir,bool Reverse, int mode)
		{
			Color LINE = Color.FromArgb(200, 200, 200), LINE2 = Color.FromArgb(0, 100, 150);
			int wid = 5, hi = 10;
			int[] xx = new int[2];
			int[] yy = new int[2];
			int x1, y1, x2, y2;
			xx[0] = xx1; xx[1] = xx2;
			yy[0] = yy1; yy[1] = yy2;
			x1 = xx.Min(); x2 = xx.Max();
			y1 = yy.Min(); y2 = yy.Max();

			if (Reverse) hi *= -1;

			if (Dir == c.Y + 1) hi *= -1;
			if (Dir == c.X)
			{
				wid = (x2 - x1) / 5;
				if (wid > 5) wid = 5;
				if (mode == 0)
				{
					Gr.Line(x1, y1, x1 + wid, y1 - hi, 1, LINE);
					Gr.Line(x1 + wid, y1 - hi, x2 - wid, y2 - hi, 1, LINE);
					Gr.Line(x2 - wid, y2 - hi, x2, y2, 1, LINE);
				}
				if (mode == 1)
				{
					Gr.StyleLine(2, x1, y1, x1 + wid, y1 - hi, LINE2);
					Gr.StyleLine(2, x1 + wid, y1 - hi, x2 - wid, y2 - hi, LINE2);
					Gr.StyleLine(2, x2 - wid, y2 - hi, x2, y2, LINE2);
				}
			}
			if (Dir == c.Y || Dir == c.Y + 1)
			{
				wid = (y2 - y1) / 5;
				if (wid > 5) wid = 5;
				if (mode == 0)
				{
					Gr.Line(x1, y1, x1 + hi, y1 + wid, 1, LINE);
					Gr.Line(x1 + hi, y1 + wid, x2 + hi, y2 - wid, 1, LINE);
					Gr.Line(x2 + hi, y2 - wid, x2, y2, 1, LINE);
				}
				if (mode == 1)
				{
					Gr.StyleLine(2, x1, y1, x1 + hi, y1 + wid, LINE2);
					Gr.StyleLine(2, x1 + hi, y1 + wid, x2 + hi, y2 - wid, LINE2);
					Gr.StyleLine(2, x2 + hi, y2 - wid, x2, y2, LINE2);
				}
			}

		}

		public void DrawHukidasi(ATSDraw Gr, int xx1, int yy1, int xx2, int yy2,int mode)
		{
			int x1, y1, x2, y2; int cx;
			int[] ar = new int[2];
			ar[0] = xx1; ar[1] = xx2;
			x1 = ar.Min(); x2 = ar.Max();
			ar[0] = yy1; ar[1] = yy2;
			y1 = ar.Min(); y2 = ar.Max();
			Color color = Color.FromArgb(200, 200, 200);

			cx = (x1 + x2) / 2;

			switch (mode)
			{
				default:
				case 0:
					Gr.Line(x1, y1, cx, y1, 1, color);
					Gr.Line(cx, y1, x2, y2, 1, color);
					break;
				case 1:
					Gr.Line(x1, y2, cx, y1, 1, color);
					Gr.Line(cx, y1, x2, y1, 1, color);
					break;
				case 2:
					Gr.Line(x1, y2, cx, y2, 1, color);
					Gr.Line(cx, y2, x2, y1, 1, color);
					break;
				case 3:
					Gr.Line(x1, y1, cx, y2, 1, color);
					Gr.Line(cx, y2, x2, y2, 1, color);
					break;
			}

		}

		public void DrawTriangleScaleX(ATSDraw Gr, int x1, int x2, int y)
		{
			Point[] pos = new Point[3];
			Color color = Color.FromArgb(0, 100, 200);

			pos[0] = new Point(x1, y);
			pos[1] = new Point(x1 - 10, y - 6);
			pos[2] = new Point(x1 - 10, y + 6);
			Gr.FillPolygon(pos, color);

			pos[0] = new Point(x2, y);
			pos[1] = new Point(x2 + 10, y - 6);
			pos[2] = new Point(x2 + 10, y + 6);
			Gr.FillPolygon(pos, color);

			Gr.Line(x1 - 20, y, x2 + 20, y, 1, color);
		}

		public void DrawTriangleScaleY(ATSDraw Gr, int x, int y1, int y2)
		{
			Point[] pos = new Point[3];
			Color color = Color.FromArgb(0, 100, 200);

			pos[0] = new Point(x, y1);
			pos[1] = new Point(x - 6, y1 + 10);
			pos[2] = new Point(x + 6, y1 + 10);
			Gr.FillPolygon(pos, color);

			pos[0] = new Point(x, y2);
			pos[1] = new Point(x - 6, y2 - 10);
			pos[2] = new Point(x + 6, y2 - 10);
			Gr.FillPolygon(pos, color);

			Gr.Line(x, y1 + 20, x, y2 - 20, 1, color);

		}


	}
}
