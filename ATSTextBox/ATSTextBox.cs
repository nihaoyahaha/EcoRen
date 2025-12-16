using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Text;
using System.Windows.Forms;

namespace ATSTextBox
{
	public partial class ATSTextBox : TextBox
	{
		public ATSTextBox()
		{
			InitializeComponent();
		}

		protected override void OnTextChanged(EventArgs e)
		{
			int caret = this.SelectionStart;
			char[] arr = this.Text.ToCharArray();
			int dec = 0;
			for (int i = 0; i < arr.Length; i++)
			{
				if (arr[i] < '0' || arr[i] > '9')
				{
					arr[i] = ' '; dec++;
				}
			}
			string str = new string(arr);
			string[] sp = str.Split(' ');
			str = "";
			foreach (string ss in sp)
			{
				str += ss;
			}


			this.Text = str;
			if (caret - dec >= 0) this.Select(caret - dec, 0);

			base.OnTextChanged(e);
		}

		protected override void OnKeyPress(KeyPressEventArgs e)
		{
			if (e.KeyChar == '-') e.KeyChar = (char)0x08;

			base.OnKeyPress(e);
		}

		[Category("値")]
		public int NumValue
		{
			get
			{
				int val;
				try
				{
					int.TryParse(this.Text, out val);
				}
				catch
				{
					val = 0;
				}
				return val;
			}
			set
			{
				this.Text = value.ToString();
			}
		}

	}
}
