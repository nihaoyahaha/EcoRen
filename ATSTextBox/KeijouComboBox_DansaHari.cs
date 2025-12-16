using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Data;
using System.Text;
using System.Windows.Forms;

using ATSCommon;
using ATSTools;
using ATSGraphics;

namespace ATSTextBox
{
	public partial class KeijouComboBox_DansaHari : UserControl
	{
		private int _iCategory = 0;
		private int _iKeijou;
		public int[] _intStirrupList = new int[] { c.ROD_Z, c.ROD_H, c.ROD_L, c.ROD_L135, c.ROD_L90, c.ROD_BR, c.ROD_U90, c.ROD_U180, c.ROD_U135, c.ROD_U110 }; //13
		public int[] _intCaptayList = new int[] { -1, c.ROD_E, c.ROD_AH, c.ROD_BE, c.ROD_T, c.ROD_F, c.ROD_AD }; //8

		public enum Categorys {Stirrup,Captay };

		[Category("値")]
		[Description("形状のカテゴリー")]
		public Categorys Category
		{
			get
			{
				return (Categorys)_iCategory;
			}
			set
			{
				_iCategory = (int)value;
				if (_iCategory == (int)Categorys.Stirrup) InitStirrupItems();
				if (_iCategory == (int)Categorys.Captay) InitCaptayItems();

			}
		}

		[Category("値")]
		[Description("形状番号")]
		public int Keijou
		{
			get
			{
                _iKeijou = GetKeijouNum();

				return _iKeijou;
			}
			set
			{
				_iKeijou = value;
				SetKeijouNum();
			}
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コンストラクタ
		/// </summary>
		public KeijouComboBox_DansaHari()
		{
			InitializeComponent();
			this.Height = 24;
		}


		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コントロールのロード
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void KeijouComboBox_DansaHari_Load(object sender, EventArgs e)
		{
			this.Height = 24;

			if (_iCategory == (int)Categorys.Stirrup) InitStirrupItems();
			if (_iCategory == (int)Categorys.Captay) InitCaptayItems();
		}


		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// アイテムの初期化（スターラップ編）
		/// </summary>
		private void InitStirrupItems()
		{
			DrawSymbol DS = new DrawSymbol();
			comboBox_Keijou.Items.Clear();
			for (int i = 0; i < _intStirrupList.Length; i++)
			{
				comboBox_Keijou.Items.Add(DS.GetRodName(_intStirrupList[i]));
			}
			SetKeijouNum();
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// アイテムの初期化（キャプタイ編）
		/// </summary>
		private void InitCaptayItems()
		{
			DrawSymbol DS = new DrawSymbol();
			comboBox_Keijou.Items.Clear();
			for (int i = 0; i < _intCaptayList.Length; i++)
			{
				comboBox_Keijou.Items.Add(DS.GetRodName(_intCaptayList[i]));
			}
			SetKeijouNum();
		}


		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コンボボックスのオーナードロー
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void comboBox_Keijou_DrawItem(object sender, DrawItemEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);
			DrawSymbol DS = new DrawSymbol(Gr);

			if (e.Index < 0 || e.Index >= comboBox_Keijou.Items.Count) return;

			e.DrawBackground();

			int x = e.Bounds.X;
			int y = e.Bounds.Y;

			Gr.DrawString(x + 20, y, (int)e.Font.Size, e.ForeColor, comboBox_Keijou.Items[e.Index].ToString());

			if (_iCategory == (int)Categorys.Stirrup)
			{
				if ((e.State & DrawItemState.Focus) > 0) DS.DrawStirrup(x + 5, y + 1, _intStirrupList[e.Index], Color.White, Color.FromArgb(0, 80, 170));
				else DS.DrawStirrup(x + 5, y + 1, _intStirrupList[e.Index], Color.Black, Color.FromArgb(220, 220, 255));
			}
			if (_iCategory == (int)Categorys.Captay)
			{
				if ((e.State & DrawItemState.Focus) > 0) DS.DrawStirrup(x + 5, y + 5, _intCaptayList[e.Index], Color.White, Color.FromArgb(0, 80, 170));
				else DS.DrawStirrup(x + 5, y + 5, _intCaptayList[e.Index], Color.Black, Color.FromArgb(220, 220, 255));
			}
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コンボボックスの選択要素が変更になった
		/// </summary>
		/// <param name="sender"></param>
		/// <param name="e"></param>
		private void comboBox_Keijou_SelectedIndexChanged(object sender, EventArgs e)
		{
			_iKeijou = GetKeijouNum();
		}


		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 選択されている形状番号を得る
		/// </summary>
		/// <returns></returns>
		private int GetKeijouNum()
		{
			int index = comboBox_Keijou.SelectedIndex;
			try
			{
				if (_iCategory == (int)Categorys.Stirrup) return _intStirrupList[index];
				if (_iCategory == (int)Categorys.Captay) return _intCaptayList[index];
			}
			catch
			{
				return -1;
			}
			return -1;
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 形状番号からコンボボックスを選択する
		/// </summary>
		private void SetKeijouNum()
		{
			if (_iCategory == (int)Categorys.Stirrup)
			{
				for (int i = 0; i < _intStirrupList.Length; i++)
				{
					if (_iKeijou == _intStirrupList[i]) comboBox_Keijou.SelectedIndex = i;
				}
			}
			if (_iCategory == (int)Categorys.Captay)
			{
				for (int i = 0; i < _intCaptayList.Length; i++)
				{
					if (_iKeijou == _intCaptayList[i]) comboBox_Keijou.SelectedIndex = i;
				}
			}
		}


		protected override bool ProcessDialogKey(Keys keyData)
		{
			if (keyData == Keys.Enter) keyData = Keys.Tab;
			if (keyData == (Keys.Enter | Keys.Shift)) keyData = (Keys.Tab | Keys.Shift);

			return base.ProcessDialogKey(keyData);
		}

		private void comboBox_Keijou_Enter(object sender, EventArgs e)
		{
			if (!comboBox_Keijou.DroppedDown) comboBox_Keijou.DroppedDown = true;
		}


	}
}
