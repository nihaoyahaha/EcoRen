using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

using ATSGraphics;
using EcoRenDatas;

using MouseMess = ATSCommon.MouseMess;

namespace EcoRenInputGui.DataInput
{
	public partial class UCtrl_EcoRenInput : UserControl
	{
		private EcoRen _CEcoRen = new EcoRen();

		private List<HeaderLabel> _Headers = new List<HeaderLabel>
		{
			new HeaderLabel { str1 = "階", width = 50 },
			new HeaderLabel { str1 = "リスト", width = 80 },
			new HeaderLabel { str1 = "梁幅", width = 60 },
			new HeaderLabel { str1 = "梁背", width = 60 },
			new HeaderLabel { str1 = "Fc", width = 50 },
			new HeaderLabel { str1 = "かぶり", width = 60 },
			new HeaderLabel { str1 = "主筋径", width = 60 },
			new HeaderLabel { str1 = "本数", str2 = "左上", width = 50 },
			new HeaderLabel { str1 = "本数", str2 = "左下", width = 50 },
			new HeaderLabel { str1 = "本数", str2 = "右上", width = 50 },
			new HeaderLabel { str1 = "本数", str2 = "右下", width = 50 },
			new HeaderLabel { str1 = "主筋", str2 = "鋼種", width = 60 },
			new HeaderLabel { str1 = "STP", str2 = "本数", width = 50 },
			new HeaderLabel { str1 = "STP", str2 = "径", width = 50 },
			new HeaderLabel { str1 = "STP", str2 = "ピッチ ", width = 60 },
			new HeaderLabel { str1 = "STP", str2 = "鋼種", width = 60 },
			new HeaderLabel { str1 = "内法", width = 60 }
		};

		private int _RowHi = 20;
		private int _mojisize = 10;

		private class SelPosRow
		{
			public Rectangle Rect;
			public int columnIndex, rowIndex;
			public EcoRenInput Data;
		}
		private List<SelPosRow> _selPosRows = new List<SelPosRow>();
		private List<SelPosRow> _selPosOneRows = new List<SelPosRow>();

		private stringTextBox _stringTextBox = new stringTextBox();
		private intTextBox _intTextBox = new intTextBox();

		private class StateBase
		{
			public bool bMouseHold = false;
			public Point MousePoint;
			public object Tag1;

			public List<EcoRenInput> ClipBoard = null;

			public void Reset()
			{
				bMouseHold = false;
			}
		}
		private StateBase _State = new StateBase();

		private class ItemState
		{
			public EcoRenInput data;
			public int column, row;

			public string GetString()
			{
				string str;
				switch (column)
				{
					default:
					case 0: str = $"{data.strFloor}"; break;
					case 1: str = $"{data.strListName}"; break;
					case 2: str = $"{data.BodyWidth}"; break;
					case 3: str = $"{data.BodyHeight}"; break;
					case 4: str = $"{data.Fc}"; break;
					case 5: str = $"{data.Kaburi}"; break;
					case 6: str = $"{data.mainDm}"; break;
					case 7: str = $"{data.LeftHiCount}"; break;
					case 8: str = $"{data.LeftLowCount}"; break;
					case 9: str = $"{data.RightHiCount}"; break;
					case 10: str = $"{data.RightLowCount}"; break;
					case 11: str = $"{data.mainKind}"; break;
					case 12: str = $"{data.stpCount}"; break;
					case 13: str = $"{data.stpDm}"; break;
					case 14: str = $"{data.stpPitch}"; break;
					case 15: str = $"{data.stpKind}"; break;
					case 16: str = $"{data.Uchinori}"; break;

				}

				return str;
			}

			public void SetData(string text)
			{
				switch (column)
				{
					default:
					case 0: data.strFloor = text; break;
					case 1: data.strListName = text; break;
					case 2: data.BodyWidth = Convert.ToInt32(text); break;
					case 3: data.BodyHeight = Convert.ToInt32(text); break;
					case 4: data.Fc = Convert.ToInt32(text); break;
					case 5: data.Kaburi = Convert.ToInt32(text); break;
					case 6: data.mainDm = Convert.ToInt32(text); break;
					case 7: data.LeftHiCount = Convert.ToInt32(text); break;
					case 8: data.LeftLowCount = Convert.ToInt32(text); break;
					case 9: data.RightHiCount = Convert.ToInt32(text); break;
					case 10: data.RightLowCount = Convert.ToInt32(text); break;
					case 11: data.mainKind = Convert.ToInt32(text); break;
					case 12: data.stpCount = Convert.ToInt32(text); break;
					case 13: data.stpDm = Convert.ToInt32(text); break;
					case 14: data.stpPitch = Convert.ToInt32(text); break;
					case 15: data.stpKind = Convert.ToInt32(text); break;
					case 16: data.Uchinori = Convert.ToInt32(text); break;

				}


			}

		}
		private ItemState _CItemState = new ItemState();

		private int _RowMax
		{
			get
			{
				var num = mousePanelControl_Main.Height / _RowHi - 2;
				return num;
			}
		}

		/// <summary>
		/// コンストラクタ
		/// </summary>
		public UCtrl_EcoRenInput()
		{
			InitializeComponent();

			InitControl();

			//TEST Data
			//{
			//	for (int i = 0; i < 5; i++)
			//	{
			//		var data = new EcoRenInput
			//		{
			//			strFloor = "1",
			//			strListName = "FG1",
			//			BodyWidth = 600,
			//			BodyHeight = 1200,
			//			Fc = 36,
			//			Kaburi = 180,
			//			mainDm = 35,
			//			mainKind = 390,
			//			LeftHiCount = 8,
			//			LeftLowCount = 8,
			//			RightHiCount = 8,
			//			RightLowCount = 8,
			//			stpCount = 2,
			//			stpDm = 13,
			//			stpPitch = 200,
			//			stpKind = 295,
			//			Uchinori = 4000
			//		};
			//		_CEcoRen.Datas.Add(data);
			//	}
			//	SetVScrollBar();

			//}
		}

		private void InitControl()
		{
			mousePanelControl_Main.MyPaintControl += MousePanelControl_Main_MyPaintControl;
			mousePanelControl_Main.MyMouseEvent += MousePanelControl_Main_MyMouseEvent;

			_intTextBox.Hide();
			_stringTextBox.Hide();

			_intTextBox.ArrowKeyEvent += _intTextBox_ArrowKeyEvent;
			_stringTextBox.ArrowKeyEvent += _intTextBox_ArrowKeyEvent;

			mousePanelControl_Main.Controls.Add(_intTextBox);
			mousePanelControl_Main.Controls.Add(_stringTextBox);

			vScrollBar.ValueChanged += VScrollBar_ValueChanged;
			mousePanelControl_Main.Resize += MousePanelControl_Main_Resize;
		}

		private void MousePanelControl_Main_Resize(object sender, EventArgs e)
		{
			SetVScrollBar();
			mousePanelControl_Main.MyView_Main();
		}

		/// <summary>
		/// ScrollBarの値が変わった
		/// </summary>
		private void VScrollBar_ValueChanged(object sender, EventArgs e)
		{
			mousePanelControl_Main.MyView_Main();
		}

		/// <summary>
		/// TextBoxのキーイベント
		/// </summary>
		private void _intTextBox_ArrowKeyEvent(object sender, KeyEventArg e)
		{

			if (sender.GetType() == typeof(intTextBox))
			{
				var tb = (intTextBox)sender;
				if (tb.Visible == false) return;
			}
			if (sender.GetType() == typeof(stringTextBox))
			{
				var tb = (stringTextBox)sender;
				if (tb.Visible == false) return;
			}

			var save_col = _CItemState.column;
			var save_row = _CItemState.row;

			_stringTextBox.Hide();
			_intTextBox.Hide();

			if (e.key == Keys.Escape)
			{
				vScrollBar.Enabled = true;
				mousePanelControl_Main.Focus();
				mousePanelControl_Main.MyView_Main();
				return;
			}

			if (e.key == Keys.Enter)
			{
				if (_CItemState.column <= 1) _CItemState.SetData(_stringTextBox.Text);
				else _CItemState.SetData(_intTextBox.Text);
				_CItemState.column++;
				if (_CItemState.column > 16)
				{
					_CItemState.row++;
					_CItemState.column = 0;

					if (_CItemState.row >= _CEcoRen.Datas.Count)
					{
						var lastdata = _CEcoRen.Datas.Last();
						if (lastdata != null)
						{

							_CEcoRen.Datas.Add(lastdata.Clone());
							SetVScrollBar();

							if ((_RowMax * 2 / 3) < _CEcoRen.Datas.Count) vScrollBar.Value++;

							mousePanelControl_Main.MyView_Main();
						}
					}
				}

			}
			if (e.key == Keys.Up)
			{
				_CItemState.row--;
			}
			if (e.key == Keys.Down)
			{
				_CItemState.row++;
			}

			//if (e.key == Keys.Up || e.key == Keys.Down)
			{
				var sp = _selPosRows.Find(d => d.rowIndex == _CItemState.row && d.columnIndex == _CItemState.column);
				if (sp == null)
				{
					_CItemState.column = save_col;
					_CItemState.row = save_row;
				}
				else
				{
					_CItemState.data = sp.Data;
					actionDoTextBox(sp);
				}
			}

			mousePanelControl_Main.Focus();
			mousePanelControl_Main.MyView_Main();
		}

		private void SetVScrollBar()
		{
			vScrollBar.Minimum = 0;
			vScrollBar.Maximum = _CEcoRen.Datas.Count;
			vScrollBar.LargeChange = _RowMax;

		}

		#region 描画関連

		private class ColorTable
		{
			public Color colLine = Color.FromArgb(50, 50, 50);
			public Color colLabel = Color.FromArgb(0, 180, 0);

			public Color colRow = Color.FromArgb(0, 30, 0);
			public Color colCaret = Color.FromArgb(50, 255, 255, 255);

			public Color colSelecteRect = Color.FromArgb(200, 255, 255, 255);
			public Color colSelecteRow = Color.FromArgb(100, 0, 255, 255);
		}
		private ColorTable _CColorTable = new ColorTable();


		/// <summary>
		/// 描画のメイン
		/// </summary>
		private void MousePanelControl_Main_MyPaintControl(ATSDraw Gr)
		{
			Gr.FillRect(mousePanelControl_Main.ClientRectangle, Color.Black);

			MyViewDatas(Gr);

			MyViewLabel(Gr);
		}

		private void MyViewDatas(ATSDraw Gr)
		{
			_selPosRows.Clear();
			_selPosOneRows.Clear();

			int dmy = _RowHi * 2;
			const int mojisize = 12;

			var rang_y1 = dmy;
			var rang_y2 = mousePanelControl_Main.Height;

			var vscb = vScrollBar.Value;

			for (int index = 0; index < _RowMax; index++)
			{
				var index_v = index + vscb;
				var y1 = dmy + index * _RowHi;
				var y2 = y1 + _RowHi;

				if (index_v < _CEcoRen.Datas.Count)
				{

					var data = _CEcoRen.Datas[index_v];

					if (rang_y1 <= y1 && y1 < rang_y2)
					{

						{
							if ((index_v % 2) == 0)
							{
								var col = _CColorTable.colRow;
								Gr.FillRect(0, y1, mousePanelControl_Main.Width, y2, col);
							}
						}
						{
							Gr.StringAlign(2, 0);


							var x1 = 0;
							for (int co = 0; co < _Headers.Count; co++)
							{
								var lb = _Headers[co];
								var x2 = x1 + lb.width;

								string str = "";
								switch (co)
								{
									case 0: str = $"{data.strFloor}"; break;
									case 1: str = $"{data.strListName}"; break;
									case 2: str = $"{data.BodyWidth}"; break;
									case 3: str = $"{data.BodyHeight}"; break;
									case 4: str = $"{data.Fc}"; break;
									case 5: str = $"{data.Kaburi}"; break;
									case 6: str = $"D{data.mainDm}"; break;
									case 7: str = $"{data.LeftHiCount}"; break;
									case 8: str = $"{data.LeftLowCount}"; break;
									case 9: str = $"{data.RightHiCount}"; break;
									case 10: str = $"{data.RightLowCount}"; break;
									case 11: str = $"SD{data.mainKind}"; break;
									case 12: str = $"{data.stpCount}"; break;
									case 13: str = $"D{data.stpDm}"; break;
									case 14: str = $"@{data.stpPitch}"; break;
									case 15: str = $"SD{data.stpKind}"; break;
									case 16: str = $"{data.Uchinori}"; break;


								}
								Gr.DrawString(x2 - 5, y1 + 2, mojisize, Color.White, str);
								var rect = Rectangle.FromLTRB(x1, y1 + 1, x2 - 1, y2);

								if (_CItemState.row == index_v && _CItemState.column == co)
								{
									Gr.FillRect(rect, _CColorTable.colCaret);
								}

								_selPosRows.Add(new SelPosRow { Data = data, Rect = rect, columnIndex = co, rowIndex = index_v });

								x1 = x1 + lb.width;
							}
						}
					}

					{
						var rect = Rectangle.FromLTRB(0, y1, mousePanelControl_Main.Width, y2);
						_selPosOneRows.Add(new SelPosRow { Data = data, Rect = rect, rowIndex = index_v });
					}
				}
			}
		}

		/// <summary>
		/// ラベル描画
		/// </summary>
		private void MyViewLabel(ATSDraw Gr)
		{
			{
				int x1 = 0, x2;
				int y1 = 0, y2 = mousePanelControl_Main.Height;

				Gr.Line(0, _RowHi * 2, mousePanelControl_Main.Width, _RowHi * 2, 1, _CColorTable.colLine);

				foreach (var lb in _Headers)
				{
					x2 = x1 + lb.width;
					Gr.Line(x1, y1, x1, y2, 1, _CColorTable.colLine);
					Gr.Line(x2, y1, x2, y2, 1, _CColorTable.colLine);
					var cx = (x1 + x2) / 2;
					var cy = _RowHi;

					Gr.StringAlign(1, 2);
					Gr.DrawString(cx, cy, _mojisize, _CColorTable.colLabel, lb.str1);
					Gr.StringAlign(1, 0);
					Gr.DrawString(cx, cy, _mojisize, _CColorTable.colLabel, lb.str2);

					x1 = x1 + lb.width;
				}
			}
		}

		private class HeaderLabel
		{
			public string str1 = "";
			public string str2 = "";
			public int width;
		}

		#endregion --------------------------------------------------

		private void actionDoTextBox(SelPosRow sp)
		{
			vScrollBar.Enabled = false;

			var w = _Headers[sp.columnIndex].width;

			switch (sp.columnIndex)
			{
				case 0:
				case 1:
					_stringTextBox.Location = sp.Rect.Location;
					_stringTextBox.Width = w;
					_stringTextBox.Show();
					_stringTextBox.Focus();
					_stringTextBox.Text = _CItemState.GetString();
					_stringTextBox.SelectAll();
					break;
				default:
					_intTextBox.Location = sp.Rect.Location;
					_intTextBox.Width = w;
					_intTextBox.Show();
					_intTextBox.Focus();
					_intTextBox.Text = _CItemState.GetString();
					_intTextBox.SelectAll();
					break;
			}
		}




		/// <summary>
		/// マウスイベント
		/// </summary>
		private void MousePanelControl_Main_MyMouseEvent(MouseMess Mess, Point point, int value)
		{
			var flg = DoRowSelectOperation(Mess, point, value);


		}

		private bool DoRowSelectOperation(MouseMess Mess, Point point, int value)
		{
			if (_State.bMouseHold)
			{
				if (Mess == MouseMess.Move)
				{
					#region
					var bmp = mousePanelControl_Main.GetBitmap();
					var bmp_g = Graphics.FromImage(bmp);
					var Gr = new ATSDraw(bmp_g);
					#endregion

					var x1 = Math.Min(_State.MousePoint.X, point.X);
					var y1 = Math.Min(_State.MousePoint.Y, point.Y);
					var x2 = Math.Max(_State.MousePoint.X, point.X);
					var y2 = Math.Max(_State.MousePoint.Y, point.Y);

					var rect = Rectangle.FromLTRB(x1, y1, x2, y2);

					_State.Tag1 = null;
					if (rect.Width != 0 && rect.Height != 0)
					{


						Gr.StyleLineBox(1, x1, y1, x2, y2, _CColorTable.colSelecteRect);
						var Datas = new List<EcoRenInput>();
						foreach (var sp in _selPosOneRows)
						{
							if (rect.IntersectsWith(sp.Rect))
							{
								Gr.FillRect(sp.Rect, _CColorTable.colSelecteRow);
								Datas.Add(sp.Data);
							}
						}
						_State.Tag1 = Datas;
					}
					#region
					var g = mousePanelControl_Main.CreateGraphics();
					g.DrawImage(bmp, 0, 0);
					g.Dispose();
					bmp_g.Dispose();
					bmp.Dispose();
					#endregion
					return false;
				}
				//囲んでメニュー
				if (Mess == MouseMess.LButtonUp)
				{
					if (_State.Tag1 != null)
					{
						if (_State.Tag1.GetType() == typeof(List<EcoRenInput>))
						{
							var Datas = (List<EcoRenInput>)_State.Tag1;

							RunMenuCut(Datas, point);

						}
					}
					_State.Reset();
					mousePanelControl_Main.MyView_Main();
					return false;
				}
				//ダブルクック
				if (Mess == MouseMess.LButtonDoubleClick)
				{
					foreach (var sp in _selPosRows)
					{
						if (sp.Rect.Contains(point))
						{

							_CItemState.data = sp.Data;
							_CItemState.column = sp.columnIndex;
							_CItemState.row = sp.rowIndex;

							actionDoTextBox(sp);
							_State.Reset();
							mousePanelControl_Main.MyView_Main();
							break;
						}
					}
					return false;
				}
			}
			else
			{
				if (Mess == MouseMess.LButtonDown)
				{
					_stringTextBox.Hide();
					_intTextBox.Hide();
					vScrollBar.Enabled = true;
					mousePanelControl_Main.Focus();
					_State.Tag1 = null;
					bool bHit = false;
					foreach (var sp in _selPosRows)
					{
						if (sp.Rect.Contains(point))
						{

							_CItemState.data = sp.Data;
							_CItemState.column = sp.columnIndex;
							_CItemState.row = sp.rowIndex;

							_State.bMouseHold = true;
							_State.MousePoint = point;

							mousePanelControl_Main.MyView_Main();

							bHit = true;
							break;
						}
					}
					if (bHit == false) //選択されなかった
					{
						RunMenuEmptys(point);
					}
					return false;
				}
				if (Mess == MouseMess.RButtonDown)
				{
					_stringTextBox.Hide();
					_intTextBox.Hide();
					vScrollBar.Enabled = true;
					mousePanelControl_Main.Focus();
					foreach (var sp in _selPosRows)
					{
						if (sp.Rect.Contains(point))
						{

							_CItemState.data = sp.Data;
							_CItemState.column = sp.columnIndex;
							_CItemState.row = sp.rowIndex;

							mousePanelControl_Main.MyView_Main();

							RunMenuCopy(sp.rowIndex, point);

							break;
						}
					}
					return false;
				}
				if (Mess == MouseMess.KeyDown)
				{
					var key = (Keys)value;

					if (_selPosRows.Exists(d => d.rowIndex == _CItemState.row && d.columnIndex == _CItemState.column) == false)
					{
						vScrollBar.Value = _CItemState.row;
						mousePanelControl_Main.MyView_Main();
					}

					var save_col = _CItemState.column;
					var save_row = _CItemState.row;
					if (key == Keys.Right) _CItemState.column++;
					if (key == Keys.Left) _CItemState.column--;
					if (key == Keys.Up) _CItemState.row--;
					if (key == Keys.Down) _CItemState.row++;

					if (_selPosRows.Exists(d => d.rowIndex == _CItemState.row && d.columnIndex == _CItemState.column) == false)
					{
						if (key == Keys.Up)
						{
							if (vScrollBar.Value != 0) vScrollBar.Value--;
							mousePanelControl_Main.MyView_Main();
						}
						if (key == Keys.Down)
						{
							if (vScrollBar.Value < vScrollBar.Maximum - 1) vScrollBar.Value++;
							mousePanelControl_Main.MyView_Main();
						}


						if (_selPosRows.Exists(d => d.rowIndex == _CItemState.row && d.columnIndex == _CItemState.column) == false)
						{
							_CItemState.column = save_col;
							_CItemState.row = save_row;
						}
					}

					if (key == Keys.Enter)
					{
						var sp = _selPosRows.Find(d => d.rowIndex == _CItemState.row && d.columnIndex == _CItemState.column);
						if (sp != null)
						{
							_CItemState.data = sp.Data;
							actionDoTextBox(sp);
						}
					}

					mousePanelControl_Main.MyView_Main();
					return false;
				}

				if (Mess == MouseMess.Wheel)
				{
					if (value > 0)
					{
						if (vScrollBar.Value != 0) vScrollBar.Value--;
					}
					else
					{
						if (vScrollBar.Value < vScrollBar.Maximum - 1) vScrollBar.Value++;
					}
					mousePanelControl_Main.MyView_Main();
					return false;
				}
			}

			return true;
		}

		#region RunMenuCut

		private void RunMenuCut(List<EcoRenInput> Datas, Point point)
		{
			var menuitems = new MenuItem[]
			{
				new MenuItem("コピー", CopyItems(Datas)),
				new MenuItem("削除/切り取り",DelItems(Datas)),
				new MenuItem("-"),
				new MenuItem("キャンセル")
			};


			var menu = new ContextMenu(menuitems);
			menu.Show(mousePanelControl_Main, point);
		}

		private EventHandler CopyItems(List<EcoRenInput> Datas)
		{
			return (object sender, EventArgs e) =>
			{
				_State.ClipBoard = Datas;

				SetVScrollBar();
				mousePanelControl_Main.MyView_Main();
			};
		}


		private EventHandler DelItems(List<EcoRenInput> Datas)
		{
			return (object sender, EventArgs e) =>
			{
				_State.ClipBoard = Datas;

				foreach (var data in Datas) _CEcoRen.Datas.Remove(data);
				SetVScrollBar();
				mousePanelControl_Main.MyView_Main();

			};
		}

		#endregion ----------------------------------------------

		#region RunMenuCopy

		private void RunMenuCopy(int index, Point point)
		{
			if (_State.ClipBoard != null)
			{
				var menuitems = new MenuItem[]
				{
				new MenuItem("挿入",InsertItems(_State.ClipBoard,index)),
				new MenuItem("最後の行にコピー",LastAddItems(_State.ClipBoard)),
				new MenuItem("-"),
				new MenuItem("キャンセル")

				};
				var menu = new ContextMenu(menuitems);
				menu.Show(mousePanelControl_Main, point);
			}
		}

		private EventHandler InsertItems(List<EcoRenInput> Datas, int index)
		{
			return (object sender, EventArgs e) =>
			{
				int i = index;

				foreach (var data in Datas) _CEcoRen.Datas.Insert(i++, data);
				SetVScrollBar();
				mousePanelControl_Main.MyView_Main();

			};
		}

		private EventHandler LastAddItems(List<EcoRenInput> Datas)
		{
			return (object sender, EventArgs e) =>
			{

				foreach (var data in Datas) _CEcoRen.Datas.Add(data);
				SetVScrollBar();
				mousePanelControl_Main.MyView_Main();

			};
		}

		#endregion ---------------------------------------------


		private void RunMenuEmptys(Point point)
		{
			var menuitems = new MenuItem[]
			{
				new MenuItem("新しい行の作成", AddNewRowData),
				new MenuItem("-"),
				new MenuItem("キャンセル")

			};
			var menu = new ContextMenu(menuitems);
			menu.Show(mousePanelControl_Main, point);
		}

		private void AddNewRowData(object sender, EventArgs e)
		{
			_CEcoRen.Datas.Add(new EcoRenInput());
			SetVScrollBar();
			mousePanelControl_Main.MyView_Main();
		}
	}

	class KeyEventArg : EventArgs
	{
		public Keys key;
	}

	class stringTextBox : TextBox
	{
		public int NumValue
		{
			get
			{
				if (this.Text.Length == 0) return 0;

				return Convert.ToInt32(this.Text);
			}
			set
			{
				this.Text = value.ToString();
			}
		}

		public event EventHandler<KeyEventArg> ArrowKeyEvent = null;

		public stringTextBox() : base()
		{
			this.Enter += TextBox_Enter;
			this.KeyPress += StringTextBox_KeyPress;
		}

		private void StringTextBox_KeyPress(object sender, KeyPressEventArgs e)
		{
			char c = e.KeyChar;

			if (!char.IsControl(c))
			{
				bool isLegalCharacters = (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9');
				if (!isLegalCharacters) { e.Handled = true; return; } 
			}

			if ((Keys)e.KeyChar == Keys.Enter)
			{
				if (ArrowKeyEvent != null) ArrowKeyEvent.Invoke(this, new KeyEventArg { key = (Keys)e.KeyChar });
			}
			else if ((Keys)e.KeyChar == Keys.Escape)
			{
				if (ArrowKeyEvent != null) ArrowKeyEvent.Invoke(this, new KeyEventArg { key = (Keys)e.KeyChar });
			}
		}

		private bool IsEnglishLetterOrDigit(char c)
		{
			return (c >= 'A' && c <= 'Z') ||
				   (c >= 'a' && c <= 'z') ||
				   (c >= '0' && c <= '9');
		}

		private void TextBox_Enter(object sender, EventArgs e)
		{
			this.SelectAll();
		}

		protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
		{
			if (keyData == Keys.Up || keyData == Keys.Down)
			{
				if (ArrowKeyEvent != null) ArrowKeyEvent.Invoke(this, new KeyEventArg { key = keyData });
				return true;
			}

			return base.ProcessCmdKey(ref msg, keyData);
		}

	}

	class intTextBox : TextBox
	{
		public int NumValue
		{
			get
			{
				if (this.Text.Length == 0) return 0;

				return Convert.ToInt32(this.Text);
			}
			set
			{
				this.Text = value.ToString();
			}
		}

		public event EventHandler<KeyEventArg> ArrowKeyEvent = null;

		public intTextBox() : base()
		{
			this.KeyPress += TextBox_KeyPress;
			this.Enter += TextBox_Enter;
		}

		private void TextBox_Enter(object sender, EventArgs e)
		{
			this.SelectAll();
		}

		private void TextBox_KeyPress(object sender, KeyPressEventArgs e)
		{
			var c = e.KeyChar;

			if (char.IsNumber(c))
			{
				if (c == '0')
				{
					string newText = this.Text.Substring(0, this.SelectionStart) +
									 '0' +
									 this.Text.Substring(this.SelectionStart + this.SelectionLength);

					if (newText.Length > 0 && newText[0] == '0')
					{
						e.Handled = true;
						return;
					}
				}
			}
			else if ((Keys)c == Keys.Back)
			{
			}
			else if ((Keys)e.KeyChar == Keys.Enter)
			{
				if (ArrowKeyEvent != null) ArrowKeyEvent.Invoke(this, new KeyEventArg { key = (Keys)e.KeyChar });
			}
			else if ((Keys)e.KeyChar == Keys.Escape)
			{
				if (ArrowKeyEvent != null) ArrowKeyEvent.Invoke(this, new KeyEventArg { key = (Keys)e.KeyChar });
			}
			else
			{
				e.Handled = true;
			}


		}


		protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
		{
			if (keyData == Keys.Up || keyData == Keys.Down)
			{
				if (ArrowKeyEvent != null) ArrowKeyEvent.Invoke(this, new KeyEventArg { key = keyData });
				return true;
			}

			return base.ProcessCmdKey(ref msg, keyData);
		}

	}


	class EciRecPanel : ATSTextBox.MousePanelControl
	{
		protected override bool IsInputKey(Keys keyData)
		{
			switch (keyData)
			{
				case Keys.Left: return true;
				case Keys.Right: return true;
				case Keys.Up: return true;
				case Keys.Down: return true;
			}

			return base.IsInputKey(keyData);
		}
	}
}
