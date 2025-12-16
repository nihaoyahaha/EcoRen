using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Text;
using System.Windows.Forms;
using System.Diagnostics;

namespace ATSTextBox
{
	public class MyLetterBox : TextBox
	{
		#region private 
		private bool _bNumber;
		private bool _bLetter;
		private bool _bOther;
		private bool _bMinusBack;
		private bool _bDecimalEnter;
		private bool _bEnterIsTab;
		private bool _bEnterEvent =true;
		private bool _bFloat;
		private bool _bAbsolute = false;
		private bool _bSelectAll = false;
		#endregion

		#region パラメータ
		[Category("値:文字制限")]
		[Description("数値入力が可能か")]
		public bool Number
		{
			get
			{
				return _bNumber;
			}
			set
			{
				_bNumber = value;
			}
		}
		[Category("値:文字制限")]
		[Description("アルファベット入力が可能か")]
		public bool Letter
		{
			get
			{
				return _bLetter;
			}
			set
			{
				_bLetter = value;
			}
		}
		[Category("値:文字制限")]
		[Description("その他記号入力が可能か")]
		public bool Other
		{
			get
			{
				return _bOther;
			}
			set
			{
				_bOther = value;
			}
		}

		[Category("値:機能")]
		[Description("Focus時にSelectAll")]
		public bool bSelectAll
		{
			get {
				return _bSelectAll;
			}
			set
			{
				_bSelectAll = value;
			}
		}
		[Category("値:機能")]
		[Description("[-]をバックスペース化")]
		public bool MinusBack
		{
			get
			{
				return _bMinusBack;
			}
			set
			{
				_bMinusBack = value;
			}
		}
		[Category("値:機能")]
		[Description("[.]にOKなどの意味を持たせたい場合")]
		public bool DecimalEnter
		{
			get
			{
				return _bDecimalEnter;
			}
			set
			{
				_bDecimalEnter = value;
			}
		}
		[Category("値:機能")]
		[Description("[Enter]を[Tab]に置き換える")]
		public bool EnterIsTab
		{
			get
			{
				return _bEnterIsTab;
			}
			set
			{
				_bEnterIsTab = value;
			}
		}

		[Category("値:機能")]
		[Description("[Enter]でイベントを発生させる")]
		public bool EnterEvent
		{
			get
			{
				return _bEnterEvent;
			}
			set
			{
				_bEnterEvent = value;
			}
		}


		[Category("値:機能")]
		[Description("数値に浮動小数点を含める")]
		public bool Float
		{
			get
			{
				return _bFloat;
			}
			set
			{
				_bFloat = value;
			}
		}

		[Category("値:機能")]
		[Description("整数を絶対値（負の値を許さない）")]
		public bool Absolute
		{
			get
			{
				return _bAbsolute;
			}
			set
			{
				_bAbsolute = value;
			}
		}

		[Category("値:整数")]
		[Description("テキストボックスの整数")]
		public int intNumber
		{
			get
			{
				int num;
				if (GetIntegerNum(out num)) return num;
				return 0;
			}
			set
			{
				if (Number && !Letter && !Other) Text = value.ToString();
			}
		}
		[Category("値:整数")]
		[Description("テキストボックスの小数")]
		public double doubleNumber
		{
			get
			{
				double num;
				if (GetFloatNum(out num)) return num;
				return 0;
			}
			set
			{
				Text = value.ToString();
			}
		}

		#endregion

		#region イベント
		public delegate void DecimalEnterEventHandler(MyLetterBox sender);
		[Category("オリジナルイベント")]
		[Description("[.]キーが押されたときのイベント")]
		public event DecimalEnterEventHandler DecimalEnterEvent = null;
		#endregion

		#region キーイベントの処理

		protected override void OnKeyPress(KeyPressEventArgs e)
		{
			if (MinusBack)
			{
				if (e.KeyChar == '-')
				{
					if (this.Text.Length > 0 || Absolute || Number == false)
					{
						e.KeyChar = (char)0x08;
					}
				}
			}
						
			base.OnKeyPress(e);
		}

		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (_bEnterIsTab)
			{
				if (keyData == Keys.Enter) keyData = Keys.Tab;
				if (keyData == (Keys.Enter | Keys.Shift)) keyData = (Keys.Tab | Keys.Shift);
			}
			else
			{
				if (_bEnterEvent)
				{
					if (keyData == Keys.Enter)
					{
						if (DecimalEnterEvent != null)
						{
							DecimalEnterEvent(this);
							return true;
						}
					}
				}
			}
			if (DecimalEnter)
			{
				if (keyData == Keys.Decimal)
				{
					if (DecimalEnterEvent != null)
					{
						DecimalEnterEvent(this);
						return true;
					}
				}
			}
			return base.ProcessDialogKey(keyData);
		}

		protected override bool IsInputChar(char charCode)
		{
			if (MinusBack)
			{
				if (charCode == '-') return true;
			}
			if (Float && Number && (charCode == '.')) return true;
			if (charCode == (char)0x08) return true;

			if (Char.IsNumber(charCode))
			{
				if (Number == false) return false;
			}
			else if (Char.IsLetter(charCode))
			{
				if (Letter == false) return false;
			}
			else
			{
				if (Number == false || charCode != '-')
				{
					if (Other == false) return false;
				}
			}
			
			
			return base.IsInputChar(charCode);
		}

		protected override bool ProcessDialogChar(char charCode)
		{
			return true;
		}

		#endregion

		#region Focus時に全選択

		protected override void OnEnter(EventArgs e)
		{
			if (_bSelectAll) this.SelectAll();
			base.OnEnter(e);
		}

		#endregion

		#region public メソッド

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// テキストボックスから整数を得る
		/// </summary>
		/// <param name="num"></param>
		/// <returns></returns>
		public bool GetIntegerNum(out int num)
		{
			try
			{
				bool flag = int.TryParse(this.Text, out num);
				return flag;
			}
			catch
			{
				num = 0;
				return false;
			}
		}


		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// テキストボックスから不動小数点を得る
		/// </summary>
		/// <param name="fnum"></param>
		/// <returns></returns>
		public bool GetFloatNum(out double fnum)
		{
			try
			{
				bool flag = double.TryParse(this.Text, out fnum);
				return flag;
			}
			catch
			{
				fnum = 0D;
				return false;
			}

		}

		public bool GetFloatNum(out float fnum)
		{
			try
			{
				bool flag = float.TryParse(this.Text, out fnum);
				return flag;
			}
			catch
			{
				fnum = 0F;
				return false;
			}

		}


		#endregion
	}
}
