using System;
using System.Collections.Generic;
using System.Drawing.Imaging;

using System.Text;
using System.Drawing;
using System.Windows.Forms;

namespace ATSGraphics
{
	/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
	/// <summary>
	/// 描画クラス
	/// </summary>
	/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
	public class ATSDraw
	{
		protected Graphics _Gr;
		protected StringFormat _stringformat;

		private int _save_x = 0, _save_y = 0;
		private int _font_num = 0;
		private string _font_name = "";
		private GraphicsUnit _font_unit = GraphicsUnit.Point;
		private FontStyle _font_style = FontStyle.Regular;
		private int[] _iStringAline;

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// コンストラクタ・デストラクタ
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		public ATSDraw(Graphics g)
		{
			_Gr = g;
			_stringformat = new StringFormat();
			_stringformat.Alignment = StringAlignment.Near;
			_stringformat.LineAlignment = StringAlignment.Near;

			_iStringAline = new int[2] { 0, 0 };
		}
		
		~ATSDraw()
		{
		}
		//★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
		// protected
		//★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// パターンブラシの作成
		/// </summary>
		/// <param name="pattern">パターン番号 0-11</param>
		/// <param name="color">色</param>
		/// <returns>ビットマップパターンによるブラシ</returns>
		protected TextureBrush MakePatternBrush(int pattern, Color color)
		{
			Bitmap bitmap;
			int widx, widy;
			Graphics g;
			switch (pattern)
			{
				default:
				case 0:
					widx = 1; widy = 1;
					bitmap = new Bitmap(widx, widy);
					bitmap.SetPixel(0, 0, Color.White);
					break;
				case 1:
					widx = 2; widy = 2;
					bitmap = new Bitmap(widx, widy);
					bitmap.SetPixel(0, 0, Color.White);
					bitmap.SetPixel(1, 0, Color.Black);
					bitmap.SetPixel(1, 0, Color.Black);
					bitmap.SetPixel(1, 1, Color.White);
					break;
				case 2:
					widx = 4; widy = 2;
					bitmap = new Bitmap(widx, widy);
					g = Graphics.FromImage(bitmap);
					g.FillRectangle(Brushes.Black, 0, 0, widx, widy);
					bitmap.SetPixel(0, 0, Color.White);
					bitmap.SetPixel(2, 1, Color.White);
					g.Dispose();
					break;
				case 3:
					widx = 4; widy = 4;
					bitmap = new Bitmap(widx, widy);
					g = Graphics.FromImage(bitmap);
					g.FillRectangle(Brushes.Black, 0, 0, widx, widy);
					g.FillRectangle(Brushes.White, 0, 0, 2, 2);
					g.FillRectangle(Brushes.White, 2, 2, 2, 2);
					g.Dispose();
					break;
				case 4:
					widx = 4; widy = 4;
					bitmap = new Bitmap(widx, widy);
					g = Graphics.FromImage(bitmap);
					g.FillRectangle(Brushes.Black, 0, 0, widx, widy);
					g.DrawLine(Pens.White, 0, 3, 3, 0);
					g.Dispose();
					break;
				case 5:
					widx = 4; widy = 4;
					bitmap = new Bitmap(widx, widy);
					g = Graphics.FromImage(bitmap);
					g.FillRectangle(Brushes.Black, 0, 0, widx, widy);
					g.DrawLine(Pens.White, 0, 0, 3, 3);
					g.Dispose();
					break;
				case 6:
					widx = 8; widy = 8;
					bitmap = new Bitmap(widx, widy);
					g = Graphics.FromImage(bitmap);
					g.FillRectangle(Brushes.Black, 0, 0, widx, widy);
					g.DrawLine(Pens.White, 0, 7, 7, 0);
					g.Dispose();
					break;
				case 7:
					widx = 8; widy = 8;
					bitmap = new Bitmap(widx, widy);
					g = Graphics.FromImage(bitmap);
					g.FillRectangle(Brushes.Black, 0, 0, widx, widy);
					g.DrawLine(Pens.White, 0, 0, 7, 7);
					g.Dispose();
					break;
				case 8:
					widx = 8; widy = 8;
					bitmap = new Bitmap(widx, widy);
					g = Graphics.FromImage(bitmap);
					g.FillRectangle(Brushes.Black, 0, 0, widx, widy);
					g.DrawLine(Pens.White, 0, 0, 7, 7);
					g.DrawLine(Pens.White, 0, 7, 7, 0);
					g.Dispose();
					break;
				case 9:
					widx = 4; widy = 4;
					bitmap = new Bitmap(widx, widy);
					g = Graphics.FromImage(bitmap);
					g.FillRectangle(Brushes.Black, 0, 0, widx, widy);
					g.DrawLine(Pens.White, 0, 0, 3, 0);
					g.Dispose();
					break;
				case 10:
					widx = 4; widy = 4;
					bitmap = new Bitmap(widx, widy);
					g = Graphics.FromImage(bitmap);
					g.FillRectangle(Brushes.Black, 0, 0, widx, widy);
					g.DrawLine(Pens.White, 0, 0, 0, 3);
					g.Dispose();
					break;
				case 11:
					widx = 4; widy = 4;
					bitmap = new Bitmap(widx, widy);
					g = Graphics.FromImage(bitmap);
					g.FillRectangle(Brushes.Black, 0, 0, widx, widy);
					g.DrawLine(Pens.White, 0, 0, 0, 3);
					g.DrawLine(Pens.White, 0, 0, 3, 0);
					g.Dispose();
					break;
			}
			System.Drawing.Imaging.ColorMatrix cm = new System.Drawing.Imaging.ColorMatrix();
			cm.Matrix00 = color.R / 255F;
			cm.Matrix11 = color.G / 255F;
			cm.Matrix22 = color.B / 255F;
			cm.Matrix33 = color.A / 255F;
			cm.Matrix44 = 1.0F;

			System.Drawing.Imaging.ImageAttributes ia = new System.Drawing.Imaging.ImageAttributes();
			ia.SetColorMatrix(cm);
			ia.SetColorKey(Color.Black, Color.Black);

			System.Drawing.TextureBrush brush = new System.Drawing.TextureBrush(bitmap, new Rectangle(0, 0, widx, widy), ia);
			brush.WrapMode = System.Drawing.Drawing2D.WrapMode.Tile;

			bitmap.Dispose();
			return brush;
		}
		
		
		//★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
		// public
		//★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// Line
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 線の描画
		/// </summary>
		/// <param name="x1">座標</param>
		/// <param name="y1">座標</param>
		/// <param name="x2">座標</param>
		/// <param name="y2">座標</param>
		/// <param name="wid">線幅</param>
		/// <param name="color">色</param>
		public void Line(int x1, int y1, int x2, int y2, int wid, Color color)
		{
			Pen pen = new Pen(color, (float)wid);
			_Gr.DrawLine(pen, x1, y1, x2, y2);
			pen.Dispose();
		}
		public void Line(Point start,Point end, int wid, Color color)
		{
			Pen pen = new Pen(color, (float)wid);
			_Gr.DrawLine(pen,start,end);
			pen.Dispose();
		}

		public void Lines(List<Point> pos, int wid, Color color)
		{
			if (pos.Count < 2) return;

			Pen pen = new Pen(color, (float)wid);
			pen.LineJoin = System.Drawing.Drawing2D.LineJoin.Round;
			_Gr.DrawLines(pen, pos.ToArray());
			pen.Dispose();
		}

		/// <summary>
		/// 印刷用
		/// </summary>
		public void Line(int x1, int y1, int x2, int y2, float wid, Color color)
		{
			Pen pen = new Pen(color, wid);
			_Gr.DrawLine(pen, x1, y1, x2, y2);
			pen.Dispose();
		}
		public void Lines(List<Point> pos, float wid, Color color)
		{
			if (pos.Count < 2) return;

			Pen pen = new Pen(color, wid);
			pen.LineJoin = System.Drawing.Drawing2D.LineJoin.Round;
			_Gr.DrawLines(pen, pos.ToArray());
			pen.Dispose();
		}



		/// <summary>
		/// 曲線を描く
		/// </summary>
		/// <param name="points"></param>
		/// <param name="wid"></param>
		/// <param name="color"></param>
		public void CurveLine(List<Point> points, int wid, Color color, float tension)
		{
			if (points.Count < 2) return;

			Pen pen = new Pen(color, (float)wid);
			_Gr.DrawCurve(pen, points.ToArray(), tension);
			pen.Dispose();
		}


		public void BezierLine(Point start, Point end, Point control_start, Point control_end, int wid, Color color)
		{

			Pen pen = new Pen(color, (float)wid);
			_Gr.DrawBezier(pen, start, control_start, control_end, end);
			pen.Dispose();

		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// Box
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 矩形の描画
		/// </summary>
		/// <param name="x1">座標</param>
		/// <param name="y1">座標</param>
		/// <param name="x2">座標</param>
		/// <param name="y2">座標</param>
		/// <param name="wid">線幅</param>
		/// <param name="color">色</param>
		public void Box(int x1, int y1, int x2, int y2, int wid, Color color)
		{
			Pen pen = new Pen(color, (float)wid);
			int minx, miny; int widx, widy;
			minx = x1 < x2 ? x1 : x2;
			miny = y1 < y2 ? y1 : y2;
			widx = System.Math.Abs(x2 - x1) ;
			widy = System.Math.Abs(y2 - y1) ;

			_Gr.DrawRectangle(pen, minx, miny, widx, widy);
			pen.Dispose();
		}

		public void LineBox(int x1, int y1, int x2, int y2, int wid, Color color)
		{
			Line(x1, y1, x2, y1, wid, color);
			Line(x1, y2, x2, y2, wid, color);
			Line(x1, y1, x1, y2, wid, color);
			Line(x2, y1, x2, y2, wid, color);
		}
		public void LineBox(int x1, int y1, int x2, int y2, float wid, Color color)
		{
			Line(x1, y1, x2, y1, wid, color);
			Line(x1, y2, x2, y2, wid, color);
			Line(x1, y1, x1, y2, wid, color);
			Line(x2, y1, x2, y2, wid, color);
		}

		public void LineBox(Rectangle rect, int wid, Color color)
		{
			LineBox(rect.Left, rect.Top, rect.Right, rect.Bottom, wid, color);
		}

		public void StyleLineBox(int Style, int x1, int y1, int x2, int y2, Color color)
		{
			StyleLine(Style, x1, y1, x2, y1, color);
			StyleLine(Style, x1, y2, x2, y2, color);
			StyleLine(Style, x1, y1, x1, y2, color);
			StyleLine(Style, x2, y1, x2, y2, color);
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// StyleLine
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 破線
		/// </summary>
		/// <param name="style">線種 0:直線 1:点線 2:破線 3一点破線: 4:二点破線</param>
		/// <param name="x1">座標</param>
		/// <param name="y1">座標</param>
		/// <param name="x2">座標</param>
		/// <param name="y2">座標</param>
		/// <param name="color">色</param>
		 public void StyleLine(int style,int x1, int y1, int x2, int y2, Color color)
		{
			Pen pen = new Pen(color);
			switch (style)
			{
				default:
				case 0:
					pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Solid; break;
				case 1:
					pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Dot; break;
				case 2:
					pen.DashPattern = new float[] { 4.0F, 2.0F }; break;
				case 3:
					pen.DashPattern = new float[] { 10.0F, 2.0F, 2.0F, 2.0F }; break;
				case 4:
					pen.DashPattern = new float[] { 14.0F, 2.0F, 2.0F, 2.0F, 2.0F, 2.0F }; break;
			}
			_Gr.DrawLine(pen, x1, y1, x2, y2);
			pen.Dispose();
			
		}
		 public void StyleLine(int style,Point start,Point end, Color color)
		 {
			 Pen pen = new Pen(color);
			 switch (style)
			 {
				 default:
				 case 0:
					 pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Solid; break;
				 case 1:
					 pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Dot; break;
				 case 2:
					 pen.DashPattern = new float[] { 4.0F, 2.0F }; break;
				 case 3:
					 pen.DashPattern = new float[] { 10.0F, 2.0F, 2.0F, 2.0F }; break;
				 case 4:
					 pen.DashPattern = new float[] { 14.0F, 2.0F, 2.0F, 2.0F, 2.0F, 2.0F }; break;
			 }
			 _Gr.DrawLine(pen, start, end);
			 pen.Dispose();

		 }

		 public void StyleLine(int style, int x1, int y1, int x2, int y2, float wid, Color color)
		 {
			 Pen pen = new Pen(color, wid);
			 int print_mag = 10;
			 switch (style)
			 {
				 default:
				 case 0:
					 pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Solid; break;
				 case 1:
					 pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Dot; break;
				 case 2:
					 pen.DashPattern = new float[] { 4.0F * print_mag, 2.0F * print_mag }; break;
				 case 3:
					 pen.DashPattern = new float[] { 10.0F * print_mag, 2.0F * print_mag, 2.0F * print_mag, 2.0F * print_mag }; break;
				 case 4:
					 pen.DashPattern = new float[] { 14.0F * print_mag, 2.0F * print_mag, 2.0F * print_mag, 2.0F * print_mag, 2.0F * print_mag, 2.0F * print_mag }; break;
			 }
			 _Gr.DrawLine(pen, x1, y1, x2, y2);
			 pen.Dispose();

		 }
		 public void StyleLine(int style, Point start, Point end, float wid, Color color)
		 {
			 StyleLine(style, start.X, start.Y, end.X, end.Y, wid, color);
		 }

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// FillRect
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 矩形の塗り潰し
		/// </summary>
		/// <param name="x1">座標</param>
		/// <param name="y1">座標</param>
		/// <param name="x2">座標</param>
		/// <param name="y2">座標</param>
		/// <param name="color">色</param>
		public void FillRect(int x1,int y1,int x2,int y2,Color color)
		{
			SolidBrush brush = new SolidBrush(color);
			int minx, miny; int widx, widy;
			minx = x1 < x2 ? x1 : x2;
			miny = y1 < y2 ? y1 : y2;
			widx = System.Math.Abs(x2 - x1);
			widy = System.Math.Abs(y2 - y1);

			_Gr.FillRectangle(brush, minx, miny, widx, widy);
			
			brush.Dispose();
		}
		public void FillRect(Rectangle rec, Color color)
		{
			SolidBrush brush = new SolidBrush(color);
			_Gr.FillRectangle(brush, rec);
			brush.Dispose();
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// FillPatternRect
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 矩形をパターンで塗り潰し
		/// </summary>
		/// <param name="pattern">パターン番号</param>
		/// <param name="x1">座標</param>
		/// <param name="y1">座標</param>
		/// <param name="x2">座標</param>
		/// <param name="y2">座標</param>
		/// <param name="color">色</param>
		public void FillPatternRect(int pattern, int x1, int y1, int x2, int y2, Color color)
		{
			TextureBrush brush = MakePatternBrush(pattern, color);
			int minx, miny; int widx, widy;
			minx = x1 < x2 ? x1 : x2;
			miny = y1 < y2 ? y1 : y2;
			widx = System.Math.Abs(x2 - x1);
			widy = System.Math.Abs(y2 - y1);

			_Gr.FillRectangle(brush, minx, miny, widx, widy);

			brush.Dispose();
		}
		public void FillPatternRect(int pattern, Rectangle rect, Color color)
		{
			TextureBrush brush = MakePatternBrush(pattern, color);

			_Gr.FillRectangle(brush, rect);

			brush.Dispose();
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// FillPolygon
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 多角形を塗り潰し
		/// </summary>
		/// <param name="points">頂点のリスト</param>
		/// <param name="color">色</param>
		public void FillPolygon(Point[] points, Color color)
		{
			SolidBrush brush = new SolidBrush(color);
			_Gr.FillPolygon(brush, points);
			brush.Dispose();
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// FillPatternPolygon
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 多角形をパターンで塗り潰し
		/// </summary>
		/// <param name="pattern">パターン番号</param>
		/// <param name="points">頂点のリスト</param>
		/// <param name="color">色</param>
		public void FillPatternPolygon(int pattern, Point[] points, Color color)
		{
			TextureBrush brush = MakePatternBrush(pattern, color);
			_Gr.FillPolygon(brush, points);
			brush.Dispose();
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// FillRegion
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 指定の色で領域を塗り潰す
		/// </summary>
		/// <param name="pattern"></param>
		/// <param name="reg"></param>
		/// <param name="color"></param>
		public void FillRegion( Region reg, Color color)
		{
			SolidBrush brush = new SolidBrush(color);
			_Gr.FillRegion(brush, reg);
			brush.Dispose();
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// FillPatternRegion
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 指定のパターンで領域を塗り潰す
		/// </summary>
		/// <param name="pattern"></param>
		/// <param name="reg"></param>
		/// <param name="color"></param>
		public void FillPatternRegion(int pattern, Region reg, Color color)
		{
			TextureBrush brush = MakePatternBrush(pattern, color);
			_Gr.FillRegion(brush, reg);
			brush.Dispose();
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// Arc
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 円弧
		/// </summary>
		/// <param name="x">座標</param>
		/// <param name="y">座標</param>
		/// <param name="r">半径</param>
		/// <param name="start_angle">書き出し角度</param>
		/// <param name="angle">角度</param>
		/// <param name="wid">線幅</param>
		/// <param name="color">色</param>
		public void Arc(int x, int y, int r, int start_angle, int angle, int wid, Color color)
		{
			Pen pen = new Pen(color, (float)wid);
			if (r <= 0) r = 1;
			Rectangle rec = new Rectangle(x - r, y - r, r * 2, r * 2);
			_Gr.DrawArc(pen, rec, -(float)start_angle, -(float)angle);
			_save_x = (int)(x + r * Math.Cos(Math.PI * -(start_angle + angle) / 180));
			_save_y = (int)(y + r * Math.Sin(Math.PI * -(start_angle + angle) / 180));

			pen.Dispose();
		}

		public void Arc(int x, int y, int r, int start_angle, int angle, float wid, Color color)
		{
			Pen pen = new Pen(color, wid);
			if (r <= 0) r = 1;
			Rectangle rec = new Rectangle(x - r, y - r, r * 2, r * 2);
			_Gr.DrawArc(pen, rec, -(float)start_angle, -(float)angle);
			_save_x = (int)(x + r * Math.Cos(Math.PI * -(start_angle + angle) / 180));
			_save_y = (int)(y + r * Math.Sin(Math.PI * -(start_angle + angle) / 180));

			pen.Dispose();
		}


		public void Arc(int x, int y, int r, float start_angle, float angle, int wid, Color color)
		{
			Pen pen = new Pen(color, (float)wid);
			if (r <= 0) r = 1;
			Rectangle rec = new Rectangle(x - r, y - r, r * 2, r * 2);
			_Gr.DrawArc(pen, rec, -start_angle, -angle);
			_save_x = (int)(x + r * Math.Cos(Math.PI * -(start_angle + angle) / 180));
			_save_y = (int)(y + r * Math.Sin(Math.PI * -(start_angle + angle) / 180));

			pen.Dispose();
		}


		public void DrawArc(int x, int y, int r, float start_angle, float angle, int wid, Color color)
		{
			Pen pen = new Pen(color, (float)wid);
			if (r <= 0) r = 1;
			Rectangle rec = new Rectangle(x - r, y - r, r * 2, r * 2);
			_Gr.DrawArc(pen, rec, start_angle, angle);
			
			pen.Dispose();
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 描画点の移動(OffsetLineのため)
		/// </summary>
		/// <param name="x">座標</param>
		/// <param name="y">座標</param>
		public void MoveTo(int x, int y)
		{
			_save_x = x; _save_y = y;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 相対移動で線を描画
		/// </summary>
		/// <param name="x"></param>
		/// <param name="y"></param>
		/// <param name="wid"></param>
		/// <param name="color"></param>
		public Point OffsetLine(int x, int y, int wid, Color color)
		{
			int cx, cy;
			Pen pen = new Pen(color, (float)wid);
			pen.StartCap = System.Drawing.Drawing2D.LineCap.Round;
			pen.EndCap = System.Drawing.Drawing2D.LineCap.Round;
			_Gr.DrawLine(pen, _save_x, _save_y, _save_x + x, _save_y + y);
			cx = _save_x + x / 2;
			cy = _save_y + y / 2;
			_save_x += x;
			_save_y += y;

			return new Point(cx, cy);
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// FillCircle
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 円弧の塗り潰し
		/// </summary>
		/// <param name="x">座標</param>
		/// <param name="y">座標</param>
		/// <param name="r">半径</param>
		/// <param name="color">色</param>
		public void FillCircle(int x, int y, int r, Color color)
		{
			SolidBrush brush = new SolidBrush(color);
			Rectangle rec = new Rectangle(x - r, y - r, r * 2, r * 2);
			_Gr.FillEllipse(brush, rec);
			brush.Dispose();
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 円をパターンで塗りつぶす
		/// </summary>
		/// <param name="pattern"></param>
		/// <param name="x"></param>
		/// <param name="y"></param>
		/// <param name="r"></param>
		/// <param name="color"></param>
		public void FillPatternCircle(int pattern, int x, int y, int r, Color color)
		{
			TextureBrush brush = MakePatternBrush(pattern, color);
			Rectangle rec = new Rectangle(x - r, y - r, r * 2, r * 2);
			_Gr.FillEllipse(brush, rec);
			brush.Dispose();
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// DrawString
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 文字列の描画
		/// </summary>
		/// <param name="x">座標</param>
		/// <param name="y">座標</param>
		/// <param name="size">フォントサイズ</param>
		/// <param name="color">色</param>
		/// <param name="str">文字列</param>
		/// <returns>描画した文字列のサイズ</returns>
		public Size DrawString(int x, int y, int size,Color color, string str)
		{
			SolidBrush brush = new SolidBrush(color);
			SizeF sf;
			Size moji_size;
			Font font;

			switch (_font_num)
			{
				default:
				case 0: font = new Font("ＭＳ ゴシック", size,_font_style,_font_unit); break;
				case 1: font = new Font(FontFamily.GenericSerif, size,_font_style,_font_unit); break;
				case 2: font = new Font(FontFamily.GenericSansSerif, size, _font_style, _font_unit); break;
				case 3: font = new Font(FontFamily.GenericMonospace, size, _font_style, _font_unit); break;
				case 4: font = new Font(_font_name, size, _font_style,_font_unit); break;
			}


			_Gr.DrawString(str, font, brush, new Point(x, y),_stringformat);
			sf=_Gr.MeasureString(str, font);
			moji_size = new Size((int)(sf.Width + 0.5), (int)(sf.Height + 0.5));
			
			brush.Dispose();
			font.Dispose();

			return moji_size;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 文字列の描画（回転）
		/// </summary>
		/// <param name="x">座標</param>
		/// <param name="y">座標</param>
		/// <param name="size">フォントサイズ</param>
		/// <param name="color">色</param>
		/// <param name="angle">角度</param>
		/// <param name="str">文字列</param>
		/// <returns></returns>
		public Size DrawString(int x, int y, int size, Color color,float angle, string str)
		{
			Size s;

			_Gr.TranslateTransform(x, y);
			_Gr.RotateTransform(angle);
			s=DrawString(0, 0, size, color, str);

			_Gr.ResetTransform();
			
			return s;
		}

		#region

		public SizeF DrawString(int x, int y, float size, Color color, string str)
		{
			SolidBrush brush = new SolidBrush(color);
			SizeF sf;
			//Size moji_size;
			Font font;

			switch (_font_num)
			{
				default:
				case 0: font = new Font("ＭＳ ゴシック", size, _font_style, _font_unit); break;
				case 1: font = new Font(FontFamily.GenericSerif, size, _font_style, _font_unit); break;
				case 2: font = new Font(FontFamily.GenericSansSerif, size, _font_style, _font_unit); break;
				case 3: font = new Font(FontFamily.GenericMonospace, size, _font_style, _font_unit); break;
				case 4: font = new Font(_font_name, size, _font_style, _font_unit); break;
			}


			_Gr.DrawString(str, font, brush, new Point(x, y), _stringformat);
			sf = _Gr.MeasureString(str, font);
			//var moji_size = new Size((int)(sf.Width + 0.5), (int)(sf.Height + 0.5));

			brush.Dispose();
			font.Dispose();

			return sf;
			//return moji_size;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 文字列の描画（回転）
		/// </summary>
		/// <param name="x">座標</param>
		/// <param name="y">座標</param>
		/// <param name="size">フォントサイズ</param>
		/// <param name="color">色</param>
		/// <param name="angle">角度</param>
		/// <param name="str">文字列</param>
		/// <returns></returns>
		public SizeF DrawString(int x, int y, float size, Color color, float angle, string str)
		{
			SizeF s;

			_Gr.TranslateTransform(x, y);
			_Gr.RotateTransform(angle);
			s = DrawString(0, 0, size, color, str);

			_Gr.ResetTransform();

			return s;
		}

		#endregion


		public Size DrawString_old(int x, int y, int size, Color color, float angle, string str)
		{
			Size s;
			System.Drawing.Drawing2D.GraphicsState gstate;

			gstate = _Gr.Save();

			_Gr.TranslateTransform(x, y);
			_Gr.RotateTransform(angle);
			s = DrawString(0, 0, size, color, str);

			_Gr.Restore(gstate);

			return s;
		}


		public Size DrawString(int x, int y, int size, Color color, float angle, float dx, float dy, string str)
		{
			Size s;

			_Gr.TranslateTransform(x, y);
			_Gr.RotateTransform(angle);
			_Gr.ScaleTransform(dx, dy);
			s = DrawString(0, 0, size, color, str);

			_Gr.ResetTransform();

			return s;
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// フォントタイプを設定する
		/// </summary>
		public void SetFontType(int num)
		{
			_font_num = num;
		}
		public void SetFontType(string name)
		{
			_font_num = 4;
			_font_name = name;
		}

		public void SetFontStyle(FontStyle style)
		{
			_font_style = style;
		}

		public void SetFontUnit(GraphicsUnit unit)
		{
			_font_unit = unit;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 文字のサイズを取得する
		/// </summary>
		/// <param name="size"></param>
		/// <param name="str"></param>
		/// <returns></returns>
		public Size GetStringSize(int size, string str)
		{
			SizeF sf;
			Size moji_size;
			Font font;
			switch (_font_num)
			{
				default:
				case 0: font = new Font("ＭＳ ゴシック", size, _font_style, _font_unit); break;
				case 1: font = new Font(FontFamily.GenericSerif, size, _font_style, _font_unit); break;
				case 2: font = new Font(FontFamily.GenericSansSerif, size, _font_style, _font_unit); break;
				case 3: font = new Font(FontFamily.GenericMonospace, size, _font_style, _font_unit); break;
				case 4: font = new Font(_font_name, size, _font_style, _font_unit); break;
			}


			sf = _Gr.MeasureString(str, font);
			moji_size = new Size((int)(sf.Width + 0.5), (int)(sf.Height + 0.5));

			font.Dispose();

			return moji_size;
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////
		// StringAlign 文字のalign設定
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 文字の起点の設定 アライン設定
		/// </summary>
		/// <param name="horizontal">横方向の起点 0:右寄せ 1:中央 2:左寄せ</param>
		/// <param name="vertical">縦方向の規定 0:上付き 1:中央 2:下付き</param>
		public void StringAlign(int horizontal, int vertical)
		{
			switch (horizontal)
			{
				case 0:
					_stringformat.Alignment = StringAlignment.Near; break;
				case 1:
					_stringformat.Alignment = StringAlignment.Center; break;
				case 2:
					_stringformat.Alignment = StringAlignment.Far; break;
			}
			switch (vertical)
			{
				case 0:
					_stringformat.LineAlignment = StringAlignment.Near; break;
				case 1:
					_stringformat.LineAlignment = StringAlignment.Center; break;
				case 2:
					_stringformat.LineAlignment = StringAlignment.Far; break;
			}
			_iStringAline[0] = horizontal;
			_iStringAline[1] = vertical;
		}

		public void GetStringAline(out int horizontal, out int vertical)
		{
			horizontal = _iStringAline[0];
			vertical = _iStringAline[1];
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// アイコンの描画
		/// </summary>
		/// <param name="x">座標</param>
		/// <param name="y">座標</param>
		/// <param name="icon">アイコン</param>
		public void DrawIcon(int x, int y, Icon icon)
		{
			_Gr.DrawIcon(icon, x, y);
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// イメージの描画
		/// </summary>
		/// <param name="x"></param>
		/// <param name="y"></param>
		/// <param name="image"></param>
		public void DrawImage(int x, int y, Image image)
		{
			_Gr.DrawImage(image, x, y);
		}

		public void DrawImage(int x, int y, Image image, ColorMap[] map)
		{
			ImageAttributes ia = new ImageAttributes();
			ia.SetRemapTable(map);
			_Gr.DrawImage(image, new Rectangle(x, y, image.Width, image.Height), 0, 0, image.Width, image.Height, GraphicsUnit.Pixel, ia);
		}

		public void DrawImage(int x, int y, Image image, float Transparency)
		{
			ImageAttributes ia = new ImageAttributes();
			ColorMatrix cm = new ColorMatrix();
			cm.Matrix00 = 1;
			cm.Matrix11 = 1;
			cm.Matrix22 = 1;
			cm.Matrix33 = Transparency;
			cm.Matrix44 = 1;

			ia.SetColorMatrix(cm);

			_Gr.DrawImage(image, new Rectangle(x, y, image.Width, image.Height), 0, 0, image.Width, image.Height, GraphicsUnit.Pixel, ia);
		}
		
		public void DrawImageGray(int x, int y, Image image)
		{
			ImageAttributes ia = new ImageAttributes();
			ColorMatrix cm = new ColorMatrix();
			cm.Matrix00 = 1;
			cm.Matrix01 = 1;
			cm.Matrix02 = 1;
			cm.Matrix10 = 1;
			cm.Matrix11 = 1;
			cm.Matrix12 = 1;
			cm.Matrix20 = 1;
			cm.Matrix21 = 1;
			cm.Matrix22 = 1;
		
			ia.SetColorMatrix(cm);

			_Gr.DrawImage(image, new Rectangle(x, y, image.Width, image.Height), 0, 0, image.Width, image.Height, GraphicsUnit.Pixel, ia);
		}
		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// クリッピング領域を指定する
		/// </summary>
		/// <param name="rgn">リージョン</param>
		public void SetClipRegion(Region rgn)
		{
			_Gr.Clip = rgn;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// クリッピング領域を返す
		/// </summary>
		/// <returns></returns>
		public Region GetClipRegion()
		{
			return _Gr.Clip;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// クリップ領域をリセットする
		/// </summary>
		public void ResetClip()
		{
			_Gr.ResetClip();
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 座標系を回転して、元のGraphcisのステータスを返す
		/// </summary>
		/// <param name="x"></param>
		/// <param name="y"></param>
		/// <param name="angle"></param>
		/// <returns></returns>
		public System.Drawing.Drawing2D.GraphicsState SetGraphicsAngle(int x, int y, float angle)
		{
			System.Drawing.Drawing2D.GraphicsState gstate;

			gstate = _Gr.Save();
			_Gr.TranslateTransform(x, y);
			_Gr.RotateTransform(angle);

			return gstate;
		}

		/// <summary>
		/// グラフィックステートをリセットする
		/// </summary>
		public void ResetGraphicsState()
		{
			_Gr.ResetTransform();
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// Graphicsステータスをセットする(回転した座標系を戻すのに使用)
		/// </summary>
		/// <param name="gstate"></param>
		public void SetGraphicsState(System.Drawing.Drawing2D.GraphicsState gstate)
		{
			_Gr.Restore(gstate);
		}

		public Graphics GetGraphics()
		{
			return _Gr;
		}

	}
}
