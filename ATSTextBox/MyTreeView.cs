using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Drawing;

using ATSGraphics;

namespace ATSTextBox
{
	public abstract class MyTreeView : TreeView
	{
	
		private class StateBase
		{
			public bool bHold = false;
			public TreeNode Node = null;

			public void Reset()
			{
				bHold = false;
				Node = null;
			}
		}
		private StateBase _State = new StateBase();


		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コンストラクタ
		/// </summary>
		public MyTreeView()
			: base()
		{
			this.MouseLeave += MyTreeView_MouseLeave;
			this.MouseDown += MyTreeView_MouseDown;
			this.MouseUp += MyTreeView_MouseUp;
		}

		private void MyTreeView_MouseUp(object sender, MouseEventArgs e)
		{
			if (e.Button == MouseButtons.Left)
			{
				if (_State.bHold)
				{
					TreeNode Node = GetNodeAt(e.Location);
					if (Node != null)
					{
						DragAndDrop(_State.Node, Node);

					}
				}
			}
			_State.Reset();
			this.Cursor = Cursors.Default;
		}

		private void MyTreeView_MouseDown(object sender, MouseEventArgs e)
		{
			if (e.Button == MouseButtons.Left)
			{

				TreeNode Node = GetNodeAt(e.Location);
				if (Node != null)
				{
					_State.bHold = true;
					_State.Node = Node;
					this.Cursor = Cursors.Hand;
				}
				else
				{
					_State.Reset();
					this.Cursor = Cursors.Default;
				}
			}
		}
		

		private void MyTreeView_MouseLeave(object sender, EventArgs e)
		{
			_State.Reset();
			this.Cursor = Cursors.Default;
		}

		protected abstract void DragAndDrop(TreeNode node1, TreeNode node2);

		
		

	}
}
