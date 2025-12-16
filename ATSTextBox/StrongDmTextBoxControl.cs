using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Text;
using System.Windows.Forms;

using ATSCommon;

namespace ATSTextBox
{
	public partial class StrongDmTextBoxControl : UserControl
	{
		private string[] _StrongList = new string[] { "", "D", "S", "H", "U" };
		private int _iStrong = -1;
		private int _iDm = -1;

		public delegate void ValueChangedHander(int mode,int value);
		[Category("オリジナルイベント")]
		[Description("値が変更された")]
		public event ValueChangedHander ValueChange = null;
		[Category("オリジナルイベント")]
		[Description("値が変更される前")]
		public event ValueChangedHander ValueChanging = null;




		[Category("値")]
		[Description("強度記号")]
		public int Strong
		{
			get
			{
				int index = 0;
				for (int i = 0; i < _StrongList.Length; i++)
				{
					if (strongTextBox_Strong.Text == _StrongList[i])
					{
						index = i; break;
					}
				}
				return index;
			}
			set
			{
				_iStrong = value;
				strongTextBox_Strong.Text = _StrongList[value];
			}
		}

		[Category("値")]
		[Description("鉄筋径")]
		public int Dm
		{
			get
			{
				return atsTextBox_Dm.NumValue;
			}
			set
			{
				_iDm = value;
				atsTextBox_Dm.NumValue = value;
			}
		}

		[Category("値")]
		[Description("強度のタブ設定")]
		public bool StrongTabStop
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




		/// <summary>
		/// コンストラクタ
		/// </summary>
		public StrongDmTextBoxControl()
		{
			InitializeComponent();

			Strong = 1;
			StrongTabStop = true;

			atsTextBox_Dm.Enter += new EventHandler(TextBox_Enter);
			strongTextBox_Strong.Enter+=new EventHandler(TextBox_Enter);
			atsTextBox_Dm.Validating += atsTextBox_Dm_Validating;
		}

		void atsTextBox_Dm_Validating(object sender, CancelEventArgs e)
		{
			ATSCommon.RodNameList RNL = new ATSCommon.RodNameList();
			int Dm = atsTextBox_Dm.NumValue;
			int dm = RNL.GetRodIndex(Dm);
			if (dm == -1)
			{
				e.Cancel = true;
				ATSMessageBox.ShowInformation("正しい径を入力して下さい。");
			}
		}

		void TextBox_Enter(object sender, EventArgs e)
		{
			((TextBox)sender).SelectAll();
		}


		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.Enter) keyData = Keys.Tab;
			if (keyData == (Keys.Enter | Keys.Shift)) keyData = (Keys.Tab | Keys.Shift);
			
			return base.ProcessDialogKey(keyData);
		}

		private void strongTextBox_Strong_TextChanged(object sender, EventArgs e)
		{
			if (ValueChanging != null) ValueChanging(0, _iStrong);
			_iStrong = Strong;
			if (ValueChange != null) ValueChange(0, Strong);
		}

		private void atsTextBox_Dm_TextChanged(object sender, EventArgs e)
		{

			if (ValueChanging != null) ValueChanging(1, _iDm);
			_iDm = Dm;
			int dm = new ATSCommon.RodNameList().GetRodIndex(Dm);
			if (dm == -1) atsTextBox_Dm.ForeColor = Color.Red;
			else atsTextBox_Dm.ForeColor = SystemColors.ControlText;
				
			if (ValueChange != null) ValueChange(1, Dm);
		}
	}
}
