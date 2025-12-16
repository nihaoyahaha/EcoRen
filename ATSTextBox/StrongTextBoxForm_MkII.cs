using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace ATSTextBox
{
	partial class StrongTextBoxForm_MkII : Form
	{
		private int _Strong = 1;
		public int Strong
		{
			get
			{
				return _Strong;
			}
		}

		public StrongTextBoxForm_MkII(int Strong)
		{
			_Strong = Strong;

			InitializeComponent();
			
			listBox_Main.InitListBox(_Strong);
			listBox_Main.StrongEnterEvnet += listBox_Main_StrongEnterEvnet;

			this.Load += StrongTextBoxForm_MkII_Load;
		}

		private void listBox_Main_StrongEnterEvnet(object sender, StrongTextBoxForm_MkII.MyListBox.MyListBoxEventArgs e)
		{
			_Strong = e.Strong;
			switch (e.NextProcess)
			{
				case MyListBox.MyListBoxEventArgs.Nexts.Next: this.DialogResult = DialogResult.OK; break;
				case MyListBox.MyListBoxEventArgs.Nexts.Back: this.DialogResult = DialogResult.Retry; break;
			}
			Close();
		}

		private void StrongTextBoxForm_MkII_Load(object sender, EventArgs e)
		{
			this.Width = 14;
		}

		private class MyListBox : ListBox
		{
			public delegate void StrongEnterEventHandler(object sender, MyListBoxEventArgs e);
			public event StrongEnterEventHandler StrongEnterEvnet = null;
	
			public class MyListBoxEventArgs : EventArgs
			{
				public enum Nexts { Next = 0, Back }
				public Nexts NextProcess = Nexts.Next;
				public int Strong = 1;

				public MyListBoxEventArgs()
					: base()
				{
				}
			}


			/// <summary>
			/// コンストラクタ
			/// </summary>
			public MyListBox()
				: base()
			{
				this.MouseDoubleClick += MyListBox_MouseDoubleClick;
			}


			public void InitListBox(int Strong)
			{
				int index = 0;
				switch (Strong)
				{
					default:
					case 1: index = 0; break;
					case 2: index = 1; break;
					case 3: index = 2; break;
					case 4: index = 3; break;
				}
				SelectedIndex = index;
			}

			protected override bool ProcessDialogKey(Keys keyData)
			{
				if (StrongEnterEvnet != null)
				{
					if (keyData == Keys.Enter || keyData==Keys.Tab)
					{
						
						MyListBoxEventArgs e = new MyListBoxEventArgs();
						e.NextProcess = MyListBoxEventArgs.Nexts.Next;
						e.Strong = SelectedIndex + 1;
						StrongEnterEvnet(this, e);
					}
					if ((keyData == (Keys.Enter | Keys.Shift)) || (keyData == (Keys.Tab| Keys.Shift)))
					{
						MyListBoxEventArgs e = new MyListBoxEventArgs();
						e.NextProcess = MyListBoxEventArgs.Nexts.Back;
						e.Strong = SelectedIndex + 1;
						StrongEnterEvnet(this, e);
					}
				}

				return base.ProcessDialogKey(keyData);
			}

			private void MyListBox_MouseDoubleClick(object sender, MouseEventArgs e)
			{
				MyListBoxEventArgs ee = new MyListBoxEventArgs();
				ee.NextProcess = MyListBoxEventArgs.Nexts.Next;
				ee.Strong = SelectedIndex + 1;
				StrongEnterEvnet(this, ee);
			}

		}
	}
}
