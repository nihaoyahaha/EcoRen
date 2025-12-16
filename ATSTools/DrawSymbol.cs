using System;
using System.Collections.Generic;

using System.Text;
using System.Drawing;

using ATSCommon;
using ATSGraphics;

namespace ATSTools
{
	public class DrawSymbol
	{
		private ATSDraw _Gr;

		public DrawSymbol()
		{
		}

		public DrawSymbol(Graphics g)
		{
			_Gr = new ATSDraw(g);
		}

		public DrawSymbol(ATSDraw Gr)
		{
			_Gr = Gr;
		}

		/// <summary>
		/// スターラップの形状を描く
		/// </summary>
		/// <param name="x">座標</param>
		/// <param name="y">座標</param>
		/// <param name="keijou">形状</param>
		/// <param name="STR">基本色</param>
		/// <param name="STR_KAGE">影の色</param>
		public void DrawStirrup(int x, int y, int keijou, Color STR, Color STR_KAGE)
		{
			switch (keijou)
			{
				case c.ROD_Z:
					_Gr.Box(x, y, x + 10, y + 15, 1, STR); _Gr.Line(x + 3, y, x + 6, y + 3, 1, STR); _Gr.Line(x, y + 3, x + 3, y + 6, 1, STR);
					break;
				case c.ROD_H:
					_Gr.Line(x, y, x + 10, y, 1, STR); _Gr.Line(x + 10, y, x + 10, y + 15, 1, STR); _Gr.Line(x + 2, y + 15, x + 10, y + 15, 1, STR);
					_Gr.Line(x + 2, y + 2, x + 2, y + 15, 1, STR); _Gr.Line(x + 2, y + 2, x + 5, y + 5, 1, STR); _Gr.Line(x, y, x, y + 5, 1, STR);
					break;
				case c.ROD_L135:
					_Gr.Box(x, y, x + 10, y + 15, 1, STR_KAGE);
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 10, y + 15, 1, STR);
					_Gr.Line(x, y, x + 3, y + 3, 1, STR); _Gr.Line(x + 10, y + 15, x + 7, y + 12, 1, STR);
					break;
				case c.ROD_L:
					_Gr.Box(x, y, x + 10, y + 15, 1, STR_KAGE);
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 10, y + 15, 1, STR);
					_Gr.Line(x, y, x + 3, y + 3, 1, STR); _Gr.Line(x + 10, y + 15, x + 10, y + 12, 1, STR);
					break;
				case c.ROD_L90:
					_Gr.Box(x, y, x + 10, y + 15, 1, STR_KAGE);
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 10, y + 15, 1, STR);
					_Gr.Line(x, y, x + 4, y, 1, STR); _Gr.Line(x + 10, y + 15, x + 10, y + 12, 1, STR);
					break;
				case c.ROD_BR:
					_Gr.Box(x, y, x + 10, y + 15, 1, STR_KAGE);
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 10, y + 15, 1, STR);
					_Gr.Line(x, y, x + 2, y, 1, STR); _Gr.Line(x + 2, y, x + 2, y + 4, 1, STR); _Gr.Line(x + 10, y + 15, x + 10, y + 12, 1, STR);
					break;
				case c.ROD_U90:
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 10, y + 15, 1, STR); _Gr.Line(x + 10, y, x + 10, y + 15, 1, STR);
					_Gr.Line(x, y, x + 4, y, 1, STR); _Gr.Line(x + 7, y, x + 10, y, 1, STR);
					break;
				case c.ROD_U180:
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 10, y + 15, 1, STR); _Gr.Line(x + 10, y, x + 10, y + 15, 1, STR);
					_Gr.Line(x, y, x + 2, y, 1, STR); _Gr.Line(x + 2, y, x + 2, y + 4, 1, STR); _Gr.Line(x + 8, y, x + 10, y, 1, STR); _Gr.Line(x + 8, y, x + 8, y + 4, 1, STR);
					break;
				case c.ROD_U135:
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 10, y + 15, 1, STR); _Gr.Line(x + 10, y, x + 10, y + 15, 1, STR);
					_Gr.Line(x, y, x + 4, y + 4, 1, STR); _Gr.Line(x + 7, y + 3, x + 10, y, 1, STR);
					break;
				case c.ROD_U110:
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 10, y + 15, 1, STR); _Gr.Line(x + 10, y, x + 10, y + 15, 1, STR);
					_Gr.Line(x, y, x + 4, y + 2, 1, STR); _Gr.Line(x + 7, y + 1, x + 10, y, 1, STR);
					break;
				case c.ROD_E:
					_Gr.Line(x, y, x + 10, y, 1, STR); _Gr.Line(x, y, x + 4, y + 4, 1, STR); _Gr.Line(x + 10, y, x + 10, y + 4, 1, STR);
					break;
				case c.ROD_AH:
					_Gr.Line(x, y, x + 10, y, 1, STR); _Gr.Line(x, y, x, y + 2, 1, STR); _Gr.Line(x, y + 2, x + 4, y + 2, 1, STR); _Gr.Line(x + 10, y, x + 10, y + 4, 1, STR);
					break;
				case c.ROD_AG:
					_Gr.Line(x, y + 4, x + 10, y + 4, 1, STR); _Gr.Line(x, y + 4, x, y + 6, 1, STR); _Gr.Line(x, y + 6, x + 4, y + 6, 1, STR); _Gr.Line(x + 10, y, x + 10, y + 4, 1, STR);
					break;
				case c.ROD_BE:
					_Gr.Line(x, y, x + 10, y, 1, STR); _Gr.Line(x, y, x, y + 4, 1, STR); _Gr.Line(x + 10, y, x + 10, y + 4, 1, STR);
					break;
				case c.ROD_T:
					_Gr.Line(x, y, x + 10, y, 1, STR); _Gr.Line(x, y, x, y + 2, 1, STR); _Gr.Line(x, y + 2, x + 4, y + 2, 1, STR);
					_Gr.Line(x + 10, y, x + 10, y + 2, 1, STR); _Gr.Line(x + 7, y + 2, x + 10, y + 2, 1, STR);
					break;
				case c.ROD_F:
					_Gr.Line(x, y, x + 10, y, 1, STR); _Gr.Line(x, y, x + 4, y + 4, 1, STR); _Gr.Line(x + 7, y + 3, x + 10, y, 1, STR);
					break;
				case c.ROD_U180F:
					break;
				case c.ROD_YOUSETSU:
					_Gr.Box(x, y, x + 10, y + 15, 1, STR); _Gr.Line(x + 5, y, x + 6, y, 1, STR_KAGE);
					break;
				case c.ROD_YOTSUWARI:
					_Gr.Line(x, y, x, y + 13, 1, STR); _Gr.Line(x, y + 13, x + 3, y + 13, 1, STR);
					_Gr.Line(x, y + 15, x + 8, y + 15, 1, STR_KAGE); _Gr.Line(x + 8, y + 15, x + 8, y + 12, 1, STR_KAGE);
					_Gr.Line(x + 10, y + 15, x + 10, y + 2, 1, STR_KAGE); _Gr.Line(x + 10, y + 2, x + 7, y + 2, 1, STR_KAGE);
					_Gr.Line(x + 10, y, x + 2, y, 1, STR_KAGE); _Gr.Line(x + 2, y, x + 2, y + 3, 1, STR_KAGE);
					break;

				case c.ROD_AD:
					_Gr.Line(x, y, x + 10, y, 1, STR); _Gr.Line(x + 10, y, x + 10, y + 5, 1, STR);
					break;
				case c.ROD_DoubleAnchor:
					_Gr.Line(x, y, x, y + 15, 1, STR);
					_Gr.Line(x + 10, y, x + 10, y + 15, 1, STR);
					_Gr.Line(x, y + 15, x + 10, y + 15, 1, STR);
					break;

			}

		}

		/// <summary>
		/// 中子の形状を描く
		/// </summary>
		/// <param name="x">座標</param>
		/// <param name="y">座標</param>
		/// <param name="keijou">形状</param>
		/// <param name="STR">基本色</param>
		/// <param name="STR_KAGE">影の色</param>
		public void DrawNakago(int x, int y, int keijou, Color STR, Color STR_KAGE)
		{
			switch (keijou)
			{
				case c.ROD_Z:
					_Gr.Box(x, y, x + 7, y + 15, 1, STR); _Gr.Line(x + 2, y, x + 5, y + 3, 1, STR); _Gr.Line(x, y + 3, x + 3, y + 6, 1, STR);
					break;
				case c.ROD_H:
					_Gr.Line(x, y, x + 7, y, 1, STR); _Gr.Line(x + 7, y, x + 7, y + 15, 1, STR); _Gr.Line(x + 2, y + 15, x + 7, y + 15, 1, STR);
					_Gr.Line(x + 2, y + 2, x + 2, y + 15, 1, STR); _Gr.Line(x + 2, y + 2, x + 5, y + 5, 1, STR); _Gr.Line(x, y, x, y + 5, 1, STR);
					break;
				case c.ROD_L:
					_Gr.Box(x, y, x + 7, y + 15, 1, STR_KAGE);
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 7, y + 15, 1, STR);
					_Gr.Line(x, y, x + 3, y + 3, 1, STR); _Gr.Line(x + 7, y + 15, x + 7, y + 12, 1, STR);
					break;
				case c.ROD_L90:
					_Gr.Box(x, y, x + 7, y + 15, 1, STR_KAGE);
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 7, y + 15, 1, STR);
					_Gr.Line(x, y, x + 3, y, 1, STR); _Gr.Line(x + 7, y + 15, x + 7, y + 12, 1, STR);
					break;
				case c.ROD_L135:
					_Gr.Box(x, y, x + 7, y + 15, 1, STR_KAGE);
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 7, y + 15, 1, STR);
					_Gr.Line(x, y, x + 3, y + 3, 1, STR); _Gr.Line(x + 7, y + 15, x + 4, y + 12, 1, STR);
					break;
				case c.ROD_BR:
					_Gr.Box(x, y, x + 7, y + 15, 1, STR_KAGE);
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 7, y + 15, 1, STR);
					_Gr.Line(x, y, x + 2, y, 1, STR); _Gr.Line(x + 7, y + 15, x + 7, y + 12, 1, STR);
					_Gr.Line(x + 2, y, x + 2, y + 3, 1, STR);
					break;
				case c.ROD_U90:
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 7, y + 15, 1, STR); _Gr.Line(x + 7, y, x + 7, y + 15, 1, STR);
					_Gr.Line(x, y, x + 2, y, 1, STR); _Gr.Line(x + 5, y, x + 7, y, 1, STR);
					break;
				case c.ROD_U110:
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 7, y + 15, 1, STR); _Gr.Line(x + 7, y, x + 7, y + 15, 1, STR);
					_Gr.Line(x, y, x + 3, y + 1, 1, STR); _Gr.Line(x + 5, y + 1, x + 7, y, 1, STR);
					break;
				case c.ROD_U135:
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 7, y + 15, 1, STR); _Gr.Line(x + 7, y, x + 7, y + 15, 1, STR);
					_Gr.Line(x, y, x + 3, y + 3, 1, STR); _Gr.Line(x + 5, y + 2, x + 7, y, 1, STR);
					break;
				case c.ROD_U180:
					_Gr.Line(x, y, x, y + 15, 1, STR); _Gr.Line(x, y + 15, x + 7, y + 15, 1, STR); _Gr.Line(x + 7, y, x + 7, y + 15, 1, STR);
					_Gr.Line(x, y, x + 2, y + 0, 1, STR); _Gr.Line(x + 5, y + 0, x + 7, y, 1, STR);
					_Gr.Line(x + 2, y, x + 2, y + 3, 1, STR); _Gr.Line(x + 5, y, x + 5, y + 3, 1, STR);
					break;
				case c.ROD_F:
					_Gr.Line(x + 3, y, x + 3, y + 15, 1, STR); _Gr.Line(x + 3, y, x + 6, y + 3, 1, STR); _Gr.Line(x + 3, y + 15, x + 6, y + 15 - 3, 1, STR);
					break;
				case c.ROD_T:
					_Gr.Line(x + 3, y, x + 3, y + 15, 1, STR); _Gr.Line(x + 3, y, x + 5, y, 1, STR); _Gr.Line(x + 3, y + 15, x + 5, y + 15, 1, STR);
					_Gr.Line(x + 5, y, x + 5, y + 4, 1, STR); _Gr.Line(x + 5, y + 12, x + 5, y + 15, 1, STR);
					break;
				case c.ROD_BE:
					_Gr.Line(x + 3, y, x + 3, y + 15, 1, STR); _Gr.Line(x + 3, y, x + 6, y, 1, STR); _Gr.Line(x + 3, y + 15, x + 6, y + 15, 1, STR);
					break;
				case c.ROD_AH:
					_Gr.Line(x + 3, y, x + 3, y + 15, 1, STR); _Gr.Line(x + 3, y, x + 5, y, 1, STR); _Gr.Line(x + 3, y + 15, x + 7, y + 15, 1, STR);
					_Gr.Line(x + 5, y, x + 5, y + 4, 1, STR);
					break;
				case c.ROD_E:
					_Gr.Line(x + 3, y, x + 3, y + 15, 1, STR); _Gr.Line(x + 3, y, x + 6, y + 3, 1, STR); _Gr.Line(x + 3, y + 15, x + 7, y + 15, 1, STR);
					break;
				case c.ROD_YOUSETSU:
					_Gr.Box(x, y, x + 7, y + 15, 1, STR); _Gr.Line(x + 3, y, x + 4, y, 1, STR_KAGE);
					break;
			}
		}




		/// <summary>
		/// 鉄筋形状から形状名を返す
		/// </summary>
		/// <param name="keijou">形状</param>
		/// <returns>形状名</returns>
		public string GetRodName(int keijou)
		{
			switch (keijou)
			{
				case c.ROD_Z: return ("Z");
				case c.ROD_H: return ("H");
				case c.ROD_L135: return ("L-135");
				case c.ROD_L: return ("L");
				case c.ROD_L90: return ("L-90");
				case c.ROD_BR: return ("BR");
				case c.ROD_U90: return ("U-90");
				case c.ROD_U180: return ("U-180");
				case c.ROD_U135: return ("U-135");
				case c.ROD_U110: return ("U-110");
				case c.ROD_E: return ("E");
				case c.ROD_AH: return ("AH");
				case c.ROD_AG: return ("AG");
				case c.ROD_BE: return ("BE");
				case c.ROD_T: return ("T");
				case c.ROD_F: return ("F");
				case c.ROD_U180F: return ("U180+F");
				case c.ROD_U180T: return ("U180+T");
				case c.ROD_YOUSETSU: return ("溶接閉鎖");
				case c.ROD_YOTSUWARI: return ("四つ割り");
				case c.ROD_AD: return ("AD");
			}
			return ("な し");

		}
	}
}
