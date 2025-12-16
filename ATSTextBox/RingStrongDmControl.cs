using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Text;
using System.Windows.Forms;

using ATSGraphics;

namespace ATSTextBox
{
	public partial class RingStrongDmControl : UserControl
	{
		private string[] _StrongList = new string[] { "", "D", "S", "H", "U" };
		private int _iStrong = -1;
		private float _fDm = -1;

		public enum EventType { Strong, Dm }
		public delegate void ChangeValueEventHandler(RingStrongDmControl sender,EventType Type);
		[Category("オリジナルイベント")]
		[Description("値が変更になった")]
		public event ChangeValueEventHandler ChangeValue = null;

		[Category("値")]
		[Description("強度記号")]
		public int Strong
		{
			get
			{

				return _iStrong;
			}
			set
			{
				if (_iStrong != value)
				{
					_iStrong = value;
					if (value != -1)
					{
						if (strongTextBox_Strong.Text != _StrongList[value]) strongTextBox_Strong.Text = _StrongList[value];
					}
					else
					{
						strongTextBox_Strong.Text = "";
					}
					if (ChangeValue != null) ChangeValue(this, EventType.Strong);
				}
			}
		}

		[Category("値")]
		[Description("径")]
		public float Dm
		{
			get
			{

				return _fDm;
			}
			set
			{
				if (_fDm != value)
				{
					_fDm = value;
					if (myTextBox_Dm.Text != _fDm.ToString()) myTextBox_Dm.Text = _fDm.ToString();
					if (ChangeValue != null) ChangeValue(this, EventType.Dm);
				}
			}
		}


		[Category("値")]
		[Description("強度にTabStopを設定するか")]
		public bool StrongTabEnable
		{
			get
			{
				return strongTextBox_Strong.TabStop;
			}
			set
			{
				strongTextBox_Strong.TabStop = value;
			}
		}

		[Category("値")]
		[Description("強度のテキストカラー")]
		public Color StrongTextColor
		{
			get
			{
				return strongTextBox_Strong.ForeColor;
			}
			set
			{
				strongTextBox_Strong.ForeColor = value;
			}
		}
		[Category("値")]
		[Description("径のテキストカラー")]
		public Color DmTextColor
		{
			get
			{
				return myTextBox_Dm.ForeColor;
			}
			set
			{
				myTextBox_Dm.ForeColor = value;
			}
		}

		public RingStrongDmControl()
		{
			InitializeComponent();

			myTextBox_Dm.Enter += new EventHandler(myTextBox_Dm_Enter);
		}

		void myTextBox_Dm_Enter(object sender, EventArgs e)
		{
			myTextBox_Dm.SelectAll();
		}

		private void RingStrongDmControl_Paint(object sender, PaintEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);
			Color LINE = Color.Black;

			if (this.Enabled == false) LINE = SystemColors.GrayText;

			Gr.LineBox(0, 0, 43, 17, 1, LINE);
		}


		/// <summary>
		/// キー入力に割り込む
		/// </summary>
		/// <param name="keyData"></param>
		/// <returns></returns>
		protected override bool ProcessDialogKey(Keys keyData)
		{
			
			if (keyData == Keys.Enter)
			{
				keyData = Keys.Tab;
			}
			if (keyData == (Keys.Enter | Keys.Shift))
			{
				keyData = (Keys.Tab | Keys.Shift);
			}
			if (keyData == Keys.Add)
			{
				strongTextBox_Strong.Focus();
				return true;
			}
			if (keyData == Keys.Decimal)
			{
				keyData = Keys.OemPeriod;
			}
			return base.ProcessDialogKey(keyData);
		}


		private void myTextBox_Dm_KeyPress(object sender, KeyPressEventArgs e)
		{
			bool flag = false;
			if (Char.IsNumber(e.KeyChar)) flag = true;
			if (e.KeyChar == '.') flag = true;
			if (e.KeyChar == (char)0x08) flag = true;

			if (flag == false) e.KeyChar = ' ';

		}

		private void myTextBox_Dm_TextChanged(object sender, EventArgs e)
		{
			string str = myTextBox_Dm.Text;
			myTextBox_Dm.Text = str.Trim();

			int len = myTextBox_Dm.Text.Length;
			myTextBox_Dm.Select(len, 0);
		}

		private void strongTextBox_Strong_Leave(object sender, EventArgs e)
		{
			int index = 0;
			for (int i = 0; i < _StrongList.Length; i++)
			{
				if (strongTextBox_Strong.Text == _StrongList[i])
				{
					index = i; break;
				}
			}
			Strong = index;

		}

		private void myTextBox_Dm_Leave(object sender, EventArgs e)
		{
			try
			{
				Dm = (float)Convert.ToDouble(myTextBox_Dm.Text);
			}
			catch
			{
			}

		}

	}
}
