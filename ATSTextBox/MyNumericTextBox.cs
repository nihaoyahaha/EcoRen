using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace ATSTextBox
{
	public class MyNumericTextBox : TextBox
	{
#pragma warning disable 168 
		[Category("オリジナルオプション")]
		[Description("値（double型）")]
		public double dValue
		{
			get
			{
				try
				{
					double dnum = Convert.ToDouble(this.Text);
					if (dnum < _MyMin) dnum = _MyMin;
					if (dnum > _MyMax) dnum = _MyMax;

					return dnum;
				}
				catch (FormatException ex)
				{
					return 0F;
				}
			}
			set
			{
				double dnum = value;
				if (dnum < _MyMin) dnum = _MyMin;
				if (dnum > _MyMax) dnum = _MyMax;

				this.Text = dnum.ToString(MyFormat);
			}
		}
#pragma warning restore 168

		private double _Increment = 1F;
		[Category("オリジナルオプション")]
		[Description("増減値（double型）")]
		public double Increment
		{
			get
			{
				return _Increment;
			}
			set
			{
				_Increment = value;
			}
		}
		[Category("オリジナルオプション")]
		[Description("書式（string）")]
		public string MyFormat
		{
			get;
			set;
		}
		private double _MyMin = 0.0F, _MyMax = 100F;
		[Category("オリジナルオプション")]
		[Description("最少値（double型）")]
		public double MyMin
		{
			get
			{
				return _MyMin;
			}
			set
			{
				_MyMin = value;
			}
		}
		[Category("オリジナルオプション")]
		[Description("最大値（double型）")]
		public double MyMax
		{
			get
			{
				return _MyMax;
			}
			set
			{
				_MyMax = value;
			}
		}

		public class MyArgs : EventArgs
		{
			public Keys KeyData;
		}
		public delegate void PressCursolKeyHandler(object sender, MyArgs e);
		public event PressCursolKeyHandler PressCursolKey = null;

		/// <summary>
		/// コンストラクタ
		/// </summary>
		public MyNumericTextBox()
			: base()
		{
			this.Validated += MyNumericTextBox_Validated;
		}

		private void MyNumericTextBox_Validated(object sender, EventArgs e)
		{
			dValue = dValue;
		}

		public override bool PreProcessMessage(ref Message msg)
		{
			const int WM_KEYDOWN = 0x100;
			if (msg.Msg == WM_KEYDOWN)
			{

				Keys keyCode = ((Keys)(int)msg.WParam) & Keys.KeyCode;
				//if (keyCode == Keys.Up || keyCode == Keys.Down || keyCode == Keys.Left || keyCode == Keys.Right)
				if (keyCode == Keys.Up || keyCode == Keys.Down)
				{
					MyArgs args = new MyArgs();
					if (keyCode == Keys.Up)
					{
						args.KeyData = Keys.Up;
						DoIncrement(true);
					}
					if (keyCode == Keys.Down)
					{
						args.KeyData = Keys.Down;
						DoIncrement(false);
					}
					//if (keyCode == Keys.Left) args.KeyData = Keys.Left;
					//if (keyCode == Keys.Right) args.KeyData = Keys.Right;
					if (PressCursolKey != null) PressCursolKey(this, args);

					return true;
				}
			}

			return base.PreProcessMessage(ref msg);
		}

		public void DoIncrement(bool flag)
		{
			if (flag) dValue += _Increment;
			else dValue -= _Increment;
		}

		protected override bool IsInputKey(Keys keyData)
		{
			if (keyData == Keys.PageUp) return false;
			if (keyData == Keys.PageDown) return false;
			//if (keyData == Keys.Home) return false;
			//if (keyData == Keys.End) return false;

			return base.IsInputKey(keyData);
		}

		protected override bool IsInputChar(char charCode)
		{
			if (Char.IsNumber(charCode))
			{
				return true;
			}
			if (charCode == '.') return true;
			if (charCode == '-') return true;

			return false;

			//return base.IsInputChar(charCode);
		}
		protected override bool ProcessDialogChar(char charCode)
		{
			return true;
		}

	}
}

