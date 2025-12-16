using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Drawing;

namespace ATSTextBox
{
	public class NumArrowTextBox : TextBox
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

		public class NumKeyEventArg : EventArgs
		{
			public Keys key;
		}
		public event EventHandler<NumKeyEventArg> ArrowKeyEvent = null;

		public NumArrowTextBox() : base()
		{
			this.KeyPress += NumTextBox_KeyPress;
			this.Enter += NumTextBox_Enter;
		}

		private void NumTextBox_Enter(object sender, EventArgs e)
		{
			this.SelectAll();
		}

		private void NumTextBox_KeyPress(object sender, KeyPressEventArgs e)
		{
			var c = e.KeyChar;

			if (char.IsNumber(c))
			{

			}
			else if ((Keys)c == Keys.Back)
			{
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
				if (ArrowKeyEvent != null) ArrowKeyEvent.Invoke(this, new NumKeyEventArg { key = keyData });
				return true;
			}

			return base.ProcessCmdKey(ref msg, keyData);
		}

	}

	public class DmArrowTextBox : TextBox
	{
		public int DmValue
		{
			get
			{
				try
				{
					if (this.Text.Length == 0) return 0;
					return Convert.ToInt32(this.Text);
				}
				catch
				{
					return 0;
				}
			}
			set
			{
				this.Text = value.ToString();
			}
		}

		protected List<int> _DmList = new List<int> { 10, 13, 16, 19, 22, 25, 29, 32, 35, 38, 41, 51 };

		public class NumKeyEventArg : EventArgs
		{
			public Keys key;
		}
		public event EventHandler<NumKeyEventArg> ArrowKeyEvent = null;

		public DmArrowTextBox() : base()
		{
			this.KeyPress += NumTextBox_KeyPress;
			this.TextChanged += DmTextBox_TextChanged;
			this.Validating += DmTextBox_Validating;
			this.Enter += DmTextBox_Enter;
		}

		private void DmTextBox_Enter(object sender, EventArgs e)
		{
			this.SelectAll();
		}

		/// <summary>
		/// 評価をする
		/// </summary>
		private void DmTextBox_Validating(object sender, CancelEventArgs e)
		{
			var Dm = DmValue;
			if (_DmList.Exists(d => d == Dm) == false) e.Cancel = true;

		}

		private void DmTextBox_TextChanged(object sender, EventArgs e)
		{
			var Dm = DmValue;
			if (_DmList.Exists(d => d == Dm)) this.ForeColor = SystemColors.ControlText;
			else this.ForeColor = Color.Red;
		}

		public void UpDm()
		{
			var Dm = DmValue;
			var datas = _DmList.FindAll(d => d > Dm);
			if (datas.Count != 0) DmValue = datas.Min();
		}

		public void DownDm()
		{
			var Dm = DmValue;
			var datas = _DmList.FindAll(d => d < Dm);
			if (datas.Count != 0) DmValue = datas.Max();
		}

		private void NumTextBox_KeyPress(object sender, KeyPressEventArgs e)
		{
			var c = e.KeyChar;

			if (char.IsNumber(c))
			{

			}
			else if ((Keys)c == Keys.Back)
			{
			}
			else
			{
				e.Handled = true;
			}


		}

		/// <summary>
		/// ↑↓キー
		/// </summary>
		protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
		{
			if (keyData == Keys.Up || keyData == Keys.Down)
			{
				if (ArrowKeyEvent != null) ArrowKeyEvent.Invoke(this, new NumKeyEventArg { key = keyData });
				return true;
			}

			return base.ProcessCmdKey(ref msg, keyData);
		}

	}

	public class DSHU_ArrowTextBox : TextBox
	{
		public int Strong
		{
			get
			{
				switch (this.Text)
				{
					default:
					case "D": return 1;
					case "S": return 2;
					case "H": return 3;
					case "U": return 4;
				}
			}
			set
			{
				switch (value)
				{
					default:
					case 1: this.Text = "D"; break;
					case 2: this.Text = "S"; break;
					case 3: this.Text = "H"; break;
					case 4: this.Text = "U"; break;
				}
			}
		}




		public DSHU_ArrowTextBox() : base()
		{
			this.CharacterCasing = CharacterCasing.Upper;
			this.ImeMode = ImeMode.Disable;
			this.KeyPress += DSHUArrowTextBox_KeyPress;
		}

		private void DSHUArrowTextBox_KeyPress(object sender, KeyPressEventArgs e)
		{
			var c = e.KeyChar;

			switch (c)
			{
				case 'd':
				case 's':
				case 'h':
				case 'u':
				case 'D':
				case 'S':
				case 'H':
				case 'U':
					this.Text = $"{c}";
					NextCtrl();
					break;
			}
			e.Handled = true;
		}


		/// <summary>
		/// ↑↓キー
		/// </summary>
		protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
		{
			var filter = (Keys.Down | Keys.Up | Keys.Left | Keys.Right);
			var data = (keyData & filter);

			switch (data)
			{
				case Keys.Down: this.Text = "D"; NextCtrl(); return true;
				case Keys.Up: this.Text = "S"; NextCtrl(); return true;
				case Keys.Right: this.Text = "H"; NextCtrl(); return true;
				case Keys.Left: this.Text = "U"; NextCtrl(); return true;
			}

			return base.ProcessCmdKey(ref msg, keyData);
		}

		private void NextCtrl()
		{
			var bShift = (ModifierKeys & Keys.Shift) == Keys.Shift;

			if (bShift) return;

			var ctrl = this.Parent.GetNextControl(this, true);
			if (ctrl != null) ctrl.Focus();
		}

	}
}
