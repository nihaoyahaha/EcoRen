using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;

using ATSCommon;
using ATSTools;
using ATSGraphics;

namespace ATSTextBox
{
	public partial class MousePanelControl : UserControl
	{
		// -----------------------------------------------------------------------------------------------------------
		#region イベント

		public delegate void MyMouseEventHandler(MouseMess Mess, Point point, int value);
		[Category("オリジナルイベント")]
		[Description("マウスが操作された")]
		public event MyMouseEventHandler MyMouseEvent = null;

		public delegate void PaintControl_Handler(ATSDraw Gr);
		[Category("オリジナルイベント")]
		[Description("Paintイベントが発生した")]
		public event PaintControl_Handler MyPaintControl = null;

		public delegate void PaintControlEndHandler();
		[Category("オリジナルイベント")]
		[Description("Paintイベントが終了した")]
		public event PaintControlEndHandler MyPaintControlEndEvent = null;


		#endregion
		// -----------------------------------------------------------------------------------------------------------

		#region パラメータ

		private bool _Opaque;
		[Category("オリジナルインターフェース")]
		[Description("チラツキ軽減をする")]
		public bool Opaque
		{
			get
			{
				return _Opaque;
			}
			set
			{
				_Opaque = value;
			}
		}

		private bool _MoveChildControls;
		[Category("オリジナルインターフェース")]
		[Description("子コントロールが動く")]
		public bool MoveChildControls
		{
			get
			{
				return _MoveChildControls;
			}
			set
			{
				_MoveChildControls = value;
			}
		}

		private bool _MoveChildControls1Button;
		[Category("オリジナルインターフェース")]
		[Description("子コントロールが1Buttonで動く")]
		public bool MoveChildControls1Button
		{
			get
			{
				return _MoveChildControls1Button;
			}
			set
			{
				_MoveChildControls1Button = value;
			}
		}


		#endregion

		#region private
		private Bitmap _bitmapControl = null;

		private static class _StateMoveChildeControls
		{
			public static bool MoveChildControl = false;
			public static Control Ctrl;
			public static Point StartLocation;
			public static Point MousePoint;
			public static Cursor SaveCursor;
		}

		private class DrawATSGraphics
		{
			public Bitmap bmp;
			public Graphics bmp_g;
		}
		private DrawATSGraphics _CDrawATSGraphics = new DrawATSGraphics();

		#endregion


		// コンストラクタ
		public MousePanelControl()
		{
			InitializeComponent();

			this.SetStyle(ControlStyles.Opaque, _Opaque); //チラツキ防止

			this.MouseDown += new MouseEventHandler(MousePanelControl_MouseDown);
			this.MouseUp += new MouseEventHandler(MousePanelControl_MouseUp);
			this.MouseMove += new MouseEventHandler(MousePanelControl_MouseMove);
			this.MouseWheel += new MouseEventHandler(MousePanelControl_MouseWheel);
			this.MouseDoubleClick += new MouseEventHandler(MousePanelControl_MouseDoubleClick);
			this.KeyDown += MousePanelControl_KeyDown;
			this.KeyUp += MousePanelControl_KeyUp;

			this.ControlAdded += new ControlEventHandler(MousePanelControl_ControlAdded);
			this.ControlRemoved += new ControlEventHandler(MousePanelControl_ControlRemoved);

			_bitmapControl = new Bitmap(this.Width, this.Height);
		}


		#region マウスイベント

		private void MousePanelControl_MouseWheel(object sender, MouseEventArgs e)
		{
			if (_MoveChildControls && _StateMoveChildeControls.MoveChildControl) return;
			if (MyMouseEvent != null) MyMouseEvent(MouseMess.Wheel, e.Location, e.Delta);

		}

		private void MousePanelControl_MouseMove(object sender, MouseEventArgs e)
		{
			if (_MoveChildControls && _StateMoveChildeControls.MoveChildControl)
			{
				InnerMouseEvent(MouseMess.Move, e.Location, e.Delta);
				return;
			}
			if (MyMouseEvent != null) MyMouseEvent(MouseMess.Move, e.Location, e.Delta);

		}

		private void MousePanelControl_MouseUp(object sender, MouseEventArgs e)
		{
			if (_MoveChildControls && _StateMoveChildeControls.MoveChildControl)
			{
				if (e.Button == MouseButtons.Right) InnerMouseEvent(MouseMess.RButtonUp, e.Location, e.Delta);
				if (e.Button == MouseButtons.Left) InnerMouseEvent(MouseMess.LButtonUp, e.Location, e.Delta);
				return;
			}
			if (MyMouseEvent != null)
			{
				if (e.Button == MouseButtons.Left) MyMouseEvent(MouseMess.LButtonUp, e.Location, e.Delta);
				if (e.Button == MouseButtons.Middle) MyMouseEvent(MouseMess.MButtonUp, e.Location, e.Delta);
				if (e.Button == MouseButtons.Right) MyMouseEvent(MouseMess.RButtonUp, e.Location, e.Delta);
				if (e.Button == MouseButtons.XButton1) MyMouseEvent(MouseMess.XButton1Up, e.Location, e.Delta);
				if (e.Button == MouseButtons.XButton2) MyMouseEvent(MouseMess.XButton2Up, e.Location, e.Delta);
			}

	
		}

		private void MousePanelControl_MouseDown(object sender, MouseEventArgs e)
		{
			if (_MoveChildControls && _StateMoveChildeControls.MoveChildControl)
			{
				if (e.Button == MouseButtons.Right) InnerMouseEvent(MouseMess.RButtonDown, e.Location, e.Delta);
				return;
			}

			if (MyMouseEvent != null)
			{
				if (e.Button == MouseButtons.Left) MyMouseEvent(MouseMess.LButtonDown, e.Location, e.Delta);
				if (e.Button == MouseButtons.Middle) MyMouseEvent(MouseMess.MButtonDown, e.Location, e.Delta);
				if (e.Button == MouseButtons.Right) MyMouseEvent(MouseMess.RButtonDown, e.Location, e.Delta);
				if (e.Button == MouseButtons.XButton1) MyMouseEvent(MouseMess.XButton1Down, e.Location, e.Delta);
				if (e.Button == MouseButtons.XButton2) MyMouseEvent(MouseMess.XButton2Down, e.Location, e.Delta);
			}

		}

		private void MousePanelControl_MouseDoubleClick(object sender, MouseEventArgs e)
		{
			if (_MoveChildControls && _StateMoveChildeControls.MoveChildControl) return;
			if (MyMouseEvent != null)
			{
				if (e.Button == MouseButtons.Left) MyMouseEvent(MouseMess.LButtonDoubleClick, e.Location, e.Delta);
				if (e.Button == MouseButtons.Middle) MyMouseEvent(MouseMess.MButtonDoubleClick, e.Location, e.Delta);
				if (e.Button == MouseButtons.Right) MyMouseEvent(MouseMess.RButtonDoubleClick, e.Location, e.Delta);
			}
		}


		#endregion

		#region キーイベント
		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (MyMouseEvent != null)
			{
				MyMouseEvent(MouseMess.Key, this.PointToClient(MousePosition), Convert.ToInt32(keyData));
			}
			return base.ProcessDialogKey(keyData);
		}

		private void MousePanelControl_KeyUp(object sender, KeyEventArgs e)
		{
			if (MyMouseEvent != null)
			{
				MyMouseEvent(MouseMess.KeyUp, this.PointToClient(MousePosition), Convert.ToInt32(e.KeyData));
				_saveKey = Keys.None;
			}

		}

		private Keys _saveKey = Keys.None;
		private void MousePanelControl_KeyDown(object sender, KeyEventArgs e)
		{
			if (MyMouseEvent != null)
			{
				if (_saveKey != e.KeyData) MyMouseEvent(MouseMess.KeyDown, this.PointToClient(MousePosition), Convert.ToInt32(e.KeyData));
				_saveKey = e.KeyData;
			}
		}

		#endregion

		// コントロールのサイズが変更になった
		private void MousePanelControl_Resize(object sender, EventArgs e)
		{
			int width = this.Width;
			int height = this.Height;
			if (width == 0 || height == 0) return;

			_bitmapControl = new Bitmap(this.Width, this.Height);
			InitLocationChildeControl();
		}

		// 描画イベント
		private void MousePanelControl_Paint(object sender, PaintEventArgs e)
		{
#if !DEBUG
			try
			{
#endif
				if (_bitmapControl != null)
				{
					Graphics g_bitmap = Graphics.FromImage(_bitmapControl);
					ATSDraw Gr = new ATSDraw(g_bitmap);

					if (MyPaintControl != null) MyPaintControl(Gr); //イベントを処理する

					e.Graphics.DrawImage(_bitmapControl, 0, 0);

					g_bitmap.Dispose();
					if (MyPaintControlEndEvent != null) MyPaintControlEndEvent();
				}
#if !DEBUG
			}
			catch
			{

			}
#endif
		}

		//外部から強制的に描画イベントを開始させる
		public void MyView_Main()
		{
			Graphics g = this.CreateGraphics();
			Graphics g_bitmap = Graphics.FromImage(_bitmapControl);
			ATSDraw Gr = new ATSDraw(g_bitmap);

			if (MyPaintControl != null) MyPaintControl(Gr); //イベントを処理する

			g.DrawImage(_bitmapControl, 0, 0);

			g_bitmap.Dispose();
			g.Dispose();

			if (MyPaintControlEndEvent != null) MyPaintControlEndEvent();
		}

		/// <summary>
		/// 保持したビットマップを描画する
		/// </summary>
		public void DrawBitmap()
		{
			Graphics g = this.CreateGraphics();
			g.DrawImage(_bitmapControl, 0, 0);
			g.Dispose();
		}

		/// <summary>
		/// 複製のビットマップを返す
		/// </summary>
		/// <returns></returns>
		public Bitmap GetBitmap()
		{
			return new Bitmap(_bitmapControl);
		}

		public Bitmap GetBitmapOriginal()
		{
			return _bitmapControl;
		}

		/// <summary>
		/// ポップアップを描画する
		/// </summary>
		/// <param name="bitmap"></param>
		/// <param name="point"></param>
		public void DrawPopup(Bitmap bitmap, Point point,int margin)
		{
			int widx = bitmap.Width;
			int widy = bitmap.Height;

			int center_x = this.Width / 2;
			int center_y = this.Height / 2;

			int x, y;
			Point[] pos = new Point[3];
			int x1, y1, x2, y2;

			pos[2] = point;

			if (center_x > point.X)
			{
				x = point.X + margin;
				x1 = x2 = x;
			}
			else
			{
				x = point.X - margin - widx;
				x1 = x2 = point.X - margin;
			}
			if (center_y > point.Y)
			{
				y = point.Y + margin;
				y1 = y + 10; y2 = y + 20;
			}
			else
			{
				y = point.Y - margin - widy;
				y1 = point.Y - margin - 10; y2 = point.Y - margin - 20;
			}
			pos[0] = new Point(x1, y1);
			pos[1] = new Point(x2, y2);
			Graphics g = this.CreateGraphics();
			Graphics bitmap_g = Graphics.FromImage(_bitmapControl);
			ATSDraw Gr = new ATSDraw(bitmap_g);

			Gr.DrawImage(x, y, bitmap);
			Gr.FillPolygon(pos, Color.White);

			bitmap_g.Dispose();
			g.DrawImage(_bitmapControl, 0, 0);
			g.Dispose();

		}

		public static bool IsNumKey(Keys KeyData)
		{
			if (KeyData == Keys.NumPad0) return true;
			if (KeyData == Keys.NumPad1) return true;
			if (KeyData == Keys.NumPad2) return true;
			if (KeyData == Keys.NumPad3) return true;
			if (KeyData == Keys.NumPad4) return true;
			if (KeyData == Keys.NumPad5) return true;
			if (KeyData == Keys.NumPad6) return true;
			if (KeyData == Keys.NumPad7) return true;
			if (KeyData == Keys.NumPad8) return true;
			if (KeyData == Keys.NumPad9) return true;
			if (KeyData == Keys.D0) return true;
			if (KeyData == Keys.D1) return true;
			if (KeyData == Keys.D2) return true;
			if (KeyData == Keys.D3) return true;
			if (KeyData == Keys.D4) return true;
			if (KeyData == Keys.D5) return true;
			if (KeyData == Keys.D6) return true;
			if (KeyData == Keys.D7) return true;
			if (KeyData == Keys.D8) return true;
			if (KeyData == Keys.D9) return true;

			return false;
		}

		public static int GetNumKey(Keys KeyData)
		{
			if (KeyData == Keys.NumPad0 || KeyData == Keys.D0) return 0;
			if (KeyData == Keys.NumPad1 || KeyData == Keys.D1) return 1;
			if (KeyData == Keys.NumPad2 || KeyData == Keys.D2) return 2;
			if (KeyData == Keys.NumPad3 || KeyData == Keys.D3) return 3;
			if (KeyData == Keys.NumPad4 || KeyData == Keys.D4) return 4;
			if (KeyData == Keys.NumPad5 || KeyData == Keys.D5) return 5;
			if (KeyData == Keys.NumPad6 || KeyData == Keys.D6) return 6;
			if (KeyData == Keys.NumPad7 || KeyData == Keys.D7) return 7;
			if (KeyData == Keys.NumPad8 || KeyData == Keys.D8) return 8;
			if (KeyData == Keys.NumPad9 || KeyData == Keys.D9) return 9;

			return -1;
		}

		/// <summary>
		/// ATSGraphicsを使い始める
		/// </summary>
		/// <returns></returns>
		public ATSDraw StartDrawATSGraphics()
		{
			_CDrawATSGraphics.bmp = GetBitmap();
			_CDrawATSGraphics.bmp_g = Graphics.FromImage(_CDrawATSGraphics.bmp);

			return new ATSDraw(_CDrawATSGraphics.bmp_g);
		}

		/// <summary>
		/// ATSGraphicsを描画してDisposeする
		/// </summary>
		public void EndDrawATSGraphics()
		{
			Graphics g = this.CreateGraphics();

			g.DrawImage(_CDrawATSGraphics.bmp, 0, 0);
			g.Dispose();

			_CDrawATSGraphics.bmp_g.Dispose();
			_CDrawATSGraphics.bmp.Dispose() ;

		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
#region 子コントロールを動かすための機能


		/// <summary>
		/// 子コントロールが追加された
		/// </summary>
		void MousePanelControl_ControlAdded(object sender, ControlEventArgs e)
		{
			if (_MoveChildControls)
			{
				e.Control.MouseDown += new MouseEventHandler(Control_MouseDown);
			}
		}

		/// <summary>
		/// 子コントロールが削除された
		/// </summary>
		void MousePanelControl_ControlRemoved(object sender, ControlEventArgs e)
		{
			if (_MoveChildControls)
			{
				e.Control.MouseDown -= new MouseEventHandler(Control_MouseDown);
			}
		}

		/// <summary>
		/// 子コントロールのマウスDOWNイベント
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		void Control_MouseDown(object sender, MouseEventArgs e)
		{

			var LButton = _MoveChildControls1Button;

			if (e.Button == MouseButtons.Right || (e.Button == MouseButtons.Left && LButton))
			{
				int mx = e.X, my = e.Y;
				Control Ctrl = (Control)sender;

				int x = Ctrl.Location.X + mx;
				int y = Ctrl.Location.Y + my;

				_StateMoveChildeControls.Ctrl = Ctrl;
				_StateMoveChildeControls.StartLocation = new Point(x, y);
				_StateMoveChildeControls.MousePoint = e.Location;
				_StateMoveChildeControls.MoveChildControl = true;
				_StateMoveChildeControls.SaveCursor = this.Cursor;

				_StateMoveChildeControls.Ctrl.Hide();

				Ctrl.Enabled = false;

				this.Cursor = Cursors.Hand;

			}
		}


		/// <summary>
		/// マウスイベント
		/// </summary>
		/// <param name="Mess"></param>
		/// <param name="point"></param>
		/// <param name="value"></param>
		private void InnerMouseEvent(MouseMess Mess, Point point, int value)
		{
			if (Mess == MouseMess.Move)
			{
				int x1 = point.X - _StateMoveChildeControls.MousePoint.X;
				int y1 = point.Y - _StateMoveChildeControls.MousePoint.Y;
				int x2 = x1 + _StateMoveChildeControls.Ctrl.Width;
				int y2 = y1 + _StateMoveChildeControls.Ctrl.Height;

				Bitmap bitmap = GetBitmap();
				Graphics bitmap_G = Graphics.FromImage(bitmap);
				ATSDraw Gr = new ATSDraw(bitmap_G);

				Color COL = Color.FromArgb(200, 200, 200);
				Gr.StyleLineBox(2, x1, y1, x2, y2, COL);


				Graphics g = this.CreateGraphics();

				g.DrawImage(bitmap, 0, 0);

				g.Dispose();
				bitmap_G.Dispose();
				bitmap.Dispose();

			}
			if (Mess == MouseMess.RButtonUp|| Mess == MouseMess.LButtonUp)
			{
				int x = point.X - _StateMoveChildeControls.MousePoint.X;
				int y = point.Y - _StateMoveChildeControls.MousePoint.Y;

				_StateMoveChildeControls.Ctrl.Location = new Point(x, y);
				_StateMoveChildeControls.MoveChildControl = false;
				this.Cursor = _StateMoveChildeControls.SaveCursor;
				this.Invalidate();
				_StateMoveChildeControls.Ctrl.Enabled = true;
				_StateMoveChildeControls.Ctrl.Show();
			}
		}

		/// <summary>
		/// パネルのサイズが変わって子コントロールが隠れた場合。
		/// </summary>
		private void InitLocationChildeControl()
		{
			if (_MoveChildControls)
			{
				foreach (Control ctrl in this.Controls)
				{
					if (!this.ClientRectangle.Contains(ctrl.Bounds))
					{
						bool bRight= (ctrl.Anchor & AnchorStyles.Right) != AnchorStyles.None;
						bool bBotton = (ctrl.Anchor & AnchorStyles.Bottom) != AnchorStyles.None;

						int x, y;

						if (bRight) x = this.Width - ctrl.Width;
						else x = 0;
						if (bBotton) y = this.Height - ctrl.Height;
						else y = 0;

						ctrl.Location = new Point(x, y);
					}
				}
			}
		}

#endregion
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
	}
}
