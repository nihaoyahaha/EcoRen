using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;

using ATSCommon;
using System.Text;
using System.Windows.Forms;

namespace ATSTools
{
	public partial class LevelListAddForm : Form
	{
		public Color MyColor;
		public int Pattarn_num;
		public int Level;
		
		
		/// <summary>
		/// コンストラクタ
		/// </summary>
		/// <param name="color">色</param>
		public LevelListAddForm()
		{
			InitializeComponent();
		}


		/// <summary>
		/// ダイアログのロード
		/// </summary>
		private void LevelListAddForm_Load(object sender, EventArgs e)
		{
			for (int i = 0; i < 12; i++) comboBox_Pattern.Items.Add(i.ToString());
			if (Pattarn_num >= 0 && Pattarn_num < 12) comboBox_Pattern.SelectedIndex = Pattarn_num;
			else
			{
				comboBox_Pattern.SelectedIndex = 0;
				Pattarn_num = 0;
			}
			textBox_Level.Text = Level.ToString();
		}

		/// <summary>
		/// 色の変更
		/// </summary>
		private void button_SetColor_Click(object sender, EventArgs e)
		{
			colorDialog.ShowDialog();
			MyColor = colorDialog.Color;
			Invalidate(true);
		}

		/// <summary>
		/// オーナードロー
		/// </summary>
		private void comboBox_Pattern_DrawItem(object sender, DrawItemEventArgs e)
		{
			int x, y;
			int x1, y1, x2, y2;
			ATSGraphics.ATSDraw Gr = new ATSGraphics.ATSDraw(e.Graphics);
			Color MOJI = Color.White;

			int index = e.Index;

			Gr.FillRect(e.Bounds,Color.Black);

			x = e.Bounds.Left;
			y = e.Bounds.Top;

			if (index < 0) return;

			Gr.StringAlign(2, 0);
			Gr.DrawString(x + 30, y + 2, (int)e.Font.Size, MOJI, comboBox_Pattern.Items[e.Index].ToString());
			Gr.StringAlign(0, 0);
			x1 = x + 40; x2 = e.Bounds.Right - 20;
			y1 = y + 1; y2 = e.Bounds.Bottom - 1;

			Gr.FillPatternRect(index, x1, y1, x2, y2, MyColor);

			if ((e.State & DrawItemState.Focus) > 0)
			{
				Point[] pos = new Point[3];
				pos[0] = new Point(x, y1);
				pos[1] = new Point(x + 5, (y1 + y2) / 2);
				pos[2] = new Point(x, y2);
				Gr.FillPolygon(pos, Color.Orange);
			}
		}
		
		/// <summary>
		/// 色表示用のパレットの描画
		/// </summary>
		private void panel_Color_Paint(object sender, PaintEventArgs e)
		{
			ATSGraphics.ATSDraw Gr = new ATSGraphics.ATSDraw(e.Graphics);
			Gr.FillRect(panel_Color.ClientRectangle, MyColor);
		}

		/// <summary>
		/// OKボタンのクリック
		/// </summary>
		private void button_OK_Click(object sender, EventArgs e)
		{
			this.DialogResult = DialogResult.OK;
			Pattarn_num = comboBox_Pattern.SelectedIndex;
			int.TryParse(textBox_Level.Text, out Level);
			Close();
		}

		/// <summary>
		/// Enterを押したときの処理
		/// </summary>
		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (button_OK.Focused == false && button_Cancel.Focused == false)
			{
				if (button_SetColor.Focused) base.ProcessDialogKey(keyData);
				if (keyData == Keys.Enter) keyData = Keys.Tab;
				if (keyData == (Keys.Enter | Keys.Shift)) keyData = Keys.Tab | Keys.Shift;
			}
			return base.ProcessDialogKey(keyData);
		}

	}
}
