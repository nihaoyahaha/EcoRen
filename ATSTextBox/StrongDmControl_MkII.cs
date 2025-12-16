using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Linq;
using System.Text;
using System.Windows.Forms;

using ATSCommon;

namespace ATSTextBox
{
	public partial class StrongDmControl_MkII : UserControl
	{
		[Category("オリジナルインターフェース")]
		[Description("コントロールのスタイルの設定")]
		public BorderStyle MyBorderStyle
		{
			get
			{
				return _myBorderStyle;
			}
			set
			{
				_myBorderStyle = value;
				switch (value)
				{
					case BorderStyle.None:
						textBox_Strong.BorderStyle = BorderStyle.None;
						myLetterBox_Dm.BorderStyle = BorderStyle.None;
						textBox_Strong.Location = new Point(3, 3);
						myLetterBox_Dm.Location = new Point(17, 3);
						this.BorderStyle = BorderStyle.None;
						this.BackColor = Color.White;
						break;
					case BorderStyle.FixedSingle:
						textBox_Strong.BorderStyle = BorderStyle.None;
						myLetterBox_Dm.BorderStyle = BorderStyle.None;
						textBox_Strong.Location = new Point(2, 2);
						myLetterBox_Dm.Location = new Point(16, 2);
						this.BorderStyle = BorderStyle.FixedSingle;
						this.BackColor = Color.White;
						break;
					case BorderStyle.Fixed3D:
						textBox_Strong.BorderStyle = BorderStyle.Fixed3D;
						myLetterBox_Dm.BorderStyle = BorderStyle.Fixed3D;
						textBox_Strong.Location = new Point(0, 0);
						myLetterBox_Dm.Location = new Point(14, 0);
						this.BorderStyle = BorderStyle.None;
						this.BackColor = SystemColors.Control;
						break;
				}
			}
		}
		private BorderStyle _myBorderStyle = BorderStyle.Fixed3D;

		public event EventHandler ValueChangeEvent = null;

		public int Strong
		{
			get
			{
				return textBox_Strong.Strong;
			}
			set
			{
				textBox_Strong.Strong = value;
			}
		}
		public int Dm
		{
			get
			{
				int num;
				myLetterBox_Dm.GetIntegerNum(out num);

				return num;
			}
			set
			{
				myLetterBox_Dm.Text = value.ToString();
			}
		}

		private int _DefaultDm = 10;
		public int DefaultDm
		{
			get
			{
				return _DefaultDm;
			}
			set
			{
				_DefaultDm = value;
			}
		}

		public bool bStrongTabstop
		{
			get
			{
				return textBox_Strong.TabStop;
			}
			set
			{
				textBox_Strong.TabStop = value;
			}

		}


		private bool _bBackTabEvent = false;

		/// <summary>
		/// コンストラクタ
		/// </summary>
		public StrongDmControl_MkII()
		{
			InitializeComponent();
			textBox_Strong.BackTabEvent += textBox_Strong_BackTabEvent;
			textBox_Strong.ChangeEvent += CTRL_ChangeEvent;

			Application.Idle += Application_Idle;
			myLetterBox_Dm.TextChanged += myLetterBox_Dm_TextChanged;
			myLetterBox_Dm.Enter += new EventHandler(myLetterBox_Dm_Enter);
			myLetterBox_Dm.Validating += myLetterBox_Dm_Validating;
			myLetterBox_Dm.TextChanged += CTRL_ChangeEvent;
		}

		private void CTRL_ChangeEvent(object sender, EventArgs e)
		{
			if (ValueChangeEvent != null) ValueChangeEvent(this, new EventArgs());
		}


		#region タブで戻る処理をするためのイベント処理

		private void Application_Idle(object sender, EventArgs e)
		{
			if (_bBackTabEvent)	this.Parent.SelectNextControl(this, false, true, true, true);
			_bBackTabEvent = false;
		}
		
		private void textBox_Strong_BackTabEvent(object sender, EventArgs e)
		{
			_bBackTabEvent = true;
		}

		#endregion

		private void myLetterBox_Dm_TextChanged(object sender, EventArgs e)
		{
			RodNameList RNL = new RodNameList();
			int dm = RNL.GetRodIndex(Dm);
			if (dm == -1) myLetterBox_Dm.ForeColor = Color.Red;
			else myLetterBox_Dm.ForeColor = SystemColors.ControlText;
		}

		private void myLetterBox_Dm_Enter(object sender, EventArgs e)
		{
			myLetterBox_Dm.SelectAll();
		}

		void myLetterBox_Dm_Validating(object sender, CancelEventArgs e)
		{
			if (Dm == 0) Dm = _DefaultDm;
			RodNameList RNL = new RodNameList();
			int dm = RNL.GetRodIndex(Dm);
			if (dm == -1) e.Cancel = true;
		}


		public class StrongTextBox : TextBox
		{
			public event EventHandler BackTabEvent = null;
			public event EventHandler ChangeEvent = null;
			public int Strong
			{
				get
				{
					return _Strong;
				}
				set
				{
					_Strong = value;
					this.Text = _strStrong[value];
				}
			}


			private int _Strong = 1;

			private string[] _strStrong = new string[] { "d", "D", "S", "H", "U" };

			public StrongTextBox()
				: base()
			{
				this.Enter += StrongTextBox_Enter;
				this.MouseClick += StrongTextBox_MouseClick;
			}

			private void StrongTextBox_MouseClick(object sender, MouseEventArgs e)
			{
				CallList();
			}

			private void StrongTextBox_Enter(object sender, EventArgs e)
			{
				CallList();
			}

			private void CallList()
			{
				int strong = _Strong;

				int x = this.Bounds.X;
				int y = this.Bounds.Y + this.Height;

				Point NewLocation = Parent.PointToScreen(new Point(x, y));

				StrongTextBoxForm_MkII STB = new StrongTextBoxForm_MkII(_Strong);
				STB.Location = NewLocation;
				DialogResult res = STB.ShowDialog();
				
				_Strong = STB.Strong;
				this.Text = _strStrong[_Strong];
				STB.Dispose();

				if (ChangeEvent != null)
				{
					if (strong != _Strong)
					{
						ChangeEvent(this, new EventArgs());
					}
				}

				if (res == DialogResult.OK)
				{
					this.Parent.SelectNextControl(this, true, true, true, true);
				}
				if (res == DialogResult.Retry)
				{
					if (BackTabEvent != null) BackTabEvent(this, new EventArgs());
				}
			}

		}
	
	

	
	}

}
