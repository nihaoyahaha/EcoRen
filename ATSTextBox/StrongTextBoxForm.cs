using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;

namespace ATSTextBox
{
	partial class StrongTextBoxForm : Form
	{
		public int iStrongIndex;


		public StrongTextBoxForm()
		{
			InitializeComponent();
		}

		private void ListForm_Load(object sender, EventArgs e)
		{
			this.Size = new Size(10, 64);
			listBox_Main.Focus();
			listBox_Main.SelectedIndex = iStrongIndex - 1;

		}

		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.Enter || keyData == (Keys.Enter | Keys.Shift))
			{
				iStrongIndex = listBox_Main.SelectedIndex + 1;
				Close();
			}
			
			return base.ProcessDialogKey(keyData);
		}

		private void listBox_Main_Click(object sender, EventArgs e)
		{
			iStrongIndex = listBox_Main.SelectedIndex + 1;
			Close();
		}
	}

	public class StrongTextBox : TextBox
	{
		private string[] _StrongList = new string[] { "", "D", "S", "H", "U" };
		public StrongTextBox()
		{
			this.BorderStyle = BorderStyle.None;
		
		}

		protected override void OnEnter(EventArgs e)
		{
			call_list();

			base.OnEnter(e);
		}

		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.D || keyData == Keys.S || keyData == Keys.H || keyData == Keys.U)
			{
				string strStrong = keyData.ToString();
				this.Text = strStrong;
				return true;
			}
			if (keyData == Keys.Tab || keyData == Keys.Escape || keyData == Keys.Enter || keyData == (Keys.Enter | Keys.Shift)
				||(ModifierKeys&Keys.Shift)!=0) return base.ProcessDialogKey(keyData);
			call_list();
			return true;
			//return base.ProcessDialogKey(keyData);
		}

		protected override void OnClick(EventArgs e)
		{
			call_list();
			base.OnClick(e);
		}

		private void call_list()
		{
			int iStrongIndex = 1;
			for (int i = 0; i < _StrongList.Length; i++)
			{
				if (this.Text == _StrongList[i])
				{
					iStrongIndex = i; break;
				}
			}

			Point pos = this.Location;
			Point sPos = this.PointToScreen(new Point(0, 0));
			StrongTextBoxForm LF = new StrongTextBoxForm();
			sPos.Offset(0, 16);
			LF.Location = sPos;
			LF.iStrongIndex = iStrongIndex;
			LF.ShowDialog();
			this.Text = _StrongList[LF.iStrongIndex];

			this.SelectAll();
		}



	}

}
