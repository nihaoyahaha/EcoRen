using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Drawing;
using ATSCommon;

namespace ATSTools
{
	public class MyTools
	{
		public Rectangle GetRect(int x1, int y1, int x2, int y2)
		{
			int xx1 = Math.Min(x1, x2);
			int yy1 = Math.Min(y1, y2);
			int xx2 = Math.Max(x1, x2);
			int yy2 = Math.Max(y1, y2);

			return Rectangle.FromLTRB(xx1, yy1, xx2, yy2);
		}

		public Rectangle GetRect(Point pos1, Point pos2)
		{
			return GetRect(pos1.X, pos1.Y, pos2.X, pos2.Y);
		}
	}
}
