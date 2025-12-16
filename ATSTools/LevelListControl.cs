using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;

using System.Text;
using System.Windows.Forms;

using ATSGraphics;
using ATSCommon;


namespace ATSTools
{
	public partial class LevelListControl : UserControl
	{
		public delegate void ChangeLevelListIndexHandler(int index);
		public event ChangeLevelListIndexHandler LevelListIndexChanged = null;

		public LevelList CLevelList = null;

		[Category("値")]
		[Description("レベルリストのインデックス")]
		public int LeveLIndex
		{
			get
			{
				int index = comboBox_LevelList.SelectedIndex;
				if (index < 0 || index >= CLevelList.Count) index = -1;
				return index;
			}
			set
			{
				int index = value;
				if (CLevelList != null)
				{
					if (index < 0 || index >= CLevelList.Count) index = 0;
					if (index < comboBox_LevelList.Items.Count)
					{
						comboBox_LevelList.SelectedIndex = index;
					}
				}
			}
		}

		private bool _bLoad = false;


		/// <summary>
		/// コンストラクタ
		/// </summary>
		public LevelListControl()
		{
			InitializeComponent();

			MyIcon mi = new MyIcon();
			button_add.Image = mi.GetIcon_Plus().ToBitmap();
			button_modify.Image = mi.GetIcon_Config().ToBitmap();
			Bitmap bitmap = mi.GetIcon_Erase().ToBitmap();
			bitmap.RotateFlip(RotateFlipType.Rotate180FlipX);
			button_delete.Image = bitmap;
			_bLoad = false;
		}

		public  void LevelListControl_Load(object sender, EventArgs e)
		{
			if(SetComboBox()) _bLoad = true;

			if (CLevelList != null) CLevelList.DataUpdateEvent += new LevelList.DataUpdateEventHandler(CLevelList_DataUpdateEvent);
		}

		/// <summary>
		/// テベルリストが更新されたイベント
		/// </summary>
		void CLevelList_DataUpdateEvent()
		{
			SetComboBox();
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コンボボックスにリストを適用
		/// </summary>
		public bool SetComboBox()
		{
			if (CLevelList == null) return false;
			comboBox_LevelList.Items.Clear();
			for (int i = 0; i < CLevelList.Count; i++)
			{
				comboBox_LevelList.Items.Add(CLevelList[i].level.ToString());
			}
			return true;
		}



		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// オーナードロー
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void comboBox_LevelList_DrawItem(object sender, DrawItemEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);
			int index = e.Index;
			e.DrawBackground();
			if (index < 0) return;
			int x = e.Bounds.X;
			int y = e.Bounds.Y;

			Gr.FillRect(x, y, x + 40, y + e.Bounds.Height, Color.Black);
			Gr.FillPatternRect(CLevelList[index].Pattern_num, x+2, y+2, x + 40-2, y + e.Bounds.Height-2, CLevelList[index].color);
			string str = String.Format("{0,4}", CLevelList[index].level);
			Gr.DrawString(x + 42, y + 1, 12, e.ForeColor, str);


		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 新しいレベルの追加
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void button_add_Click(object sender, EventArgs e)
		{
			LevelListAddForm LLAF = new LevelListAddForm();
			LLAF.Pattarn_num = 0;
			LLAF.Level = 0;
			LLAF.MyColor = Color.Red;
			if (LLAF.ShowDialog() == DialogResult.OK)
			{
				if (CLevelList.GetIndexFromLevel(LLAF.Level) == -1)
				{
					CLevelList.DataAdd(LLAF.Level, LLAF.Pattarn_num, LLAF.MyColor);
					CLevelList.DataSort();
					SetComboBox();

					int index = CLevelList.GetIndexFromLevel(LLAF.Level);
					if (index != -1)
					{
						comboBox_LevelList.SelectedIndex = index;
						if (LevelListIndexChanged != null) LevelListIndexChanged(index);
					}
				}
			}
		}

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// レベルの修正
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void button_modify_Click(object sender, EventArgs e)
		{
			int index = comboBox_LevelList.SelectedIndex;
			if (index == -1) return;

			LevelListAddForm LLAF = new LevelListAddForm();
			LLAF.Pattarn_num = CLevelList[index].Pattern_num;
			LLAF.Level = CLevelList[index].level;
			LLAF.MyColor = CLevelList[index].color;
			if (LLAF.ShowDialog() == DialogResult.OK)
			{
				CLevelList[index].Pattern_num = LLAF.Pattarn_num;
				CLevelList[index].level = LLAF.Level;
				CLevelList[index].color = LLAF.MyColor;

				CLevelList.DataSort();
				SetComboBox();
				index = CLevelList.GetIndexFromLevel(LLAF.Level);
				if (index != -1)
				{
					comboBox_LevelList.SelectedIndex = index;
					if (LevelListIndexChanged != null) LevelListIndexChanged(index);
				}
			}



		}

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// レベルの削除
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void button_delete_Click(object sender, EventArgs e)
		{
			int index = comboBox_LevelList.SelectedIndex;
			if (index == -1) return;

			string mess = String.Format("レベル {0} を削除しますか？", CLevelList[index].level);
			if (MessageBox.Show(mess, "レベルの削除", MessageBoxButtons.YesNo,
				MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes)
			{
				CLevelList.DeleteData(index);
				CLevelList.DataSort();
				SetComboBox();
				index = CLevelList.GetIndexFromLevel(0);
				if (index != -1) comboBox_LevelList.SelectedIndex = index;
				else
				{
					if (comboBox_LevelList.Items.Count > 0)
					{
						comboBox_LevelList.SelectedIndex = 0;
						index = 0;
					}
				}
				if (LevelListIndexChanged != null) LevelListIndexChanged(index);
			}
		}

		private void toolTip_add_Draw(object sender, DrawToolTipEventArgs e)
		{
			e.DrawBackground();
			e.DrawBorder();
			e.DrawText();
		}

		private void comboBox_LevelList_SelectedIndexChanged(object sender, EventArgs e)
		{
			if (_bLoad == false) return;
			int index = comboBox_LevelList.SelectedIndex;
			if (index == -1) return;

			if (LevelListIndexChanged != null) LevelListIndexChanged(index);
		}
	}
}
