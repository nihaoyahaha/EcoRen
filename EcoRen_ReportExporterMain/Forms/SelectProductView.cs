using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Collections;
using System.IO;

namespace EcoRen_ReportExporterMain
{
	partial class SelectProductView : BaseForm
	{
		private ProductInfo[] _ProductList;
		public string sProductCode;
		public SelectProductView(ProductInfo[] productinfo)
		{
			InitializeComponent();

			_ProductList=productinfo;
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// ダイアログのロード
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void ProductView_Load(object sender, EventArgs e)
		{
			listView_Product.Columns.Add("コード", 60, HorizontalAlignment.Left);
			listView_Product.Columns.Add("現場名称", 700, HorizontalAlignment.Left);
			listView_Product.Columns.Add("ゼネコン", 100, HorizontalAlignment.Left);
			listView_Product.Columns.Add("サブコン", 100, HorizontalAlignment.Left);
			listView_Product.Columns.Add("設計事務所", 100, HorizontalAlignment.Left);

			if (_ProductList == null) return;
			for (int i = 0; i < _ProductList.Length; i++)
			{
				string[] list = new string[]{
					_ProductList[i].code,
					_ProductList[i].name,
					_ProductList[i].genecon,
					_ProductList[i].subcon,
					_ProductList[i].design};
				ListViewItem item = new ListViewItem(list);
				item.SubItems[0].Name = _ProductList[i].code.ToString();
				item.SubItems[1].Name = _ProductList[i].name;

				listView_Product.Items.Add(item);
			}
			for (int i = 0; i < listView_Product.Items.Count; i++)
			{
				string code = listView_Product.Items[i].SubItems[0].Text;
				if (code == sProductCode) listView_Product.SelectedIndices.Add(i);
			}
		}


		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// OKが選択された
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void button_OK_Click(object sender, EventArgs e)
		{
			if (listView_Product.SelectedIndices.Count > 0)
			{
				sProductCode =listView_Product.Items[listView_Product.SelectedIndices[0]].Text;
				InitDataFolderForm form = new InitDataFolderForm(InitDataFolderFormSelectedTabPage.BiteSettings);
				if (form.ShowDialog() == DialogResult.OK)
				{
					this.DialogResult = DialogResult.OK;
					Close();
				}
			}
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// キャンセルが押された
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void button_Cancel_Click(object sender, EventArgs e)
		{
			this.DialogResult = DialogResult.Cancel;
			Close();
		}

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// アイテムのソート
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void listView_Product_ColumnClick(object sender, ColumnClickEventArgs e)
		{
			MySort MS = new MySort(e.Column);
			listView_Product.ListViewItemSorter = MS;
		}

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// ソート用のクラス
		/// </summary>
		private class MySort : IComparer
		{
			private int col;
			public MySort()
			{
				col = 0;
			}
			public MySort(int column)
			{
				col = column;
			}
			public int Compare(object x, object y)
			{
				return String.Compare(((ListViewItem)x).SubItems[col].Text, ((ListViewItem)y).SubItems[col].Text);
			}
		}

		private void button_Search_Click(object sender, EventArgs e)
		{
			if (listView_Product.Items.Count == 0) return;
			SearchProductForm SPF = new SearchProductForm();
			if (SPF.ShowDialog() == DialogResult.OK)
			{
				string strTarget = SPF.strTarget;

				ListViewItem item = listView_Product.FindItemWithText(strTarget, true, 0);
				int index = -1;
				if (item != null)
				{
					index = listView_Product.Items.IndexOf(item);
				}
				else
				{
					for (int i = 0; i < listView_Product.Items.Count; i++)
					{
						int num = listView_Product.Items[i].SubItems[1].Text.IndexOf(strTarget);
						if (num != -1)
						{
							index = i; break;
						}
					}
				}
				if (index == -1)
				{
					ErrMsg = new ErrorMessage("CM00019");
					MessageBox.Show(ErrMsg.ErrorMsg, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Information);
					return;
				}



				listView_Product.EnsureVisible(index);
				listView_Product.SelectedIndices.Clear();
				listView_Product.SelectedIndices.Add(index);
				listView_Product.Focus();
			}
		}

}

	/// <summary>
	/// 現場名称等情報の格納クラス
	/// </summary>
	class ProductInfo
	{
		public string code, name, genecon, subcon, design;
	}
}
