using System;
using System.Collections.Generic;

using System.Text;
using System.Drawing;
using DataReadWrite;


namespace ATSCommon
{
	public class LevelList
	{
		public delegate void DataUpdateEventHandler();
		public event DataUpdateEventHandler DataUpdateEvent = null;

		public int Count
		{
			get
			{
				return Data.Count;
			}
		}
		public string Filename;

		public LevelList()
		{
			Data = new List<DataArray>();
			Data.Add(new DataArray { color = Color.Blue, Pattern_num = 0 });
		}
		
		public DataArray this[int index]
		{
			get
			{
				if (index < 0 || index >= Count) throw new Exception("LevelListで境界外のインデックスが指定されました。:" + index.ToString());
				return Data[index];
			}
		}


		public List<DataArray> Data;
		public class DataArray
		{
			public DataArray(){ }
			public DataArray(int lev, int pat,Color col)
			{
				level = lev;
				Pattern_num = pat;
				color = col;
			}
			public int level;
			public int Pattern_num;
			public Color color;
		}

		//--------------
		#region メソッド

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データを加える
		/// </summary>
		/// <param name="level">レベル</param>
		/// <param name="pattern">網掛けパターン番頭</param>
		/// <param name="color">網掛けの色</param>
		public void DataAdd(int level, int pattern, Color color)
		{
			Data.Add(new DataArray(level, pattern, color));
			if (DataUpdateEvent != null) DataUpdateEvent();
		}

		public void DataSort()
		{
			Data.Sort(DataSortCompare);
			if (DataUpdateEvent != null) DataUpdateEvent();
		}

		private int DataSortCompare(DataArray data1, DataArray data2)
		{
			return data2.level - data1.level;
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// レベルからデータのインデックスを得る
		/// </summary>
		/// <param name="level">レベル</param>
		/// <returns>インデックス</returns>
		public int GetIndexFromLevel(int level)
		{
			for (int i = 0; i < Data.Count; i++) if (Data[i].level == level) return i;

			return -1;
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データの削除
		/// </summary>
		/// <param name="index">インデックス</param>
		public void DeleteData(int index)
		{
			Data.RemoveAt(index);
			if (DataUpdateEvent != null) DataUpdateEvent();
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データの読み込み
		/// </summary>
		/// <param name="Filename">ファイル名</param>
		/// <returns>結果</returns>
		public bool DataRead(string Filename)
		{
			DataRead DR = new DataRead();
			DataArray data = new DataArray();
			int R = 0, G = 0, B = 0;
			int level = 0, pattern_num = 0;
			Color color;
			if (DR.Open(Filename) == false) return false;

			string name, str; int num; float fnum;

			Data.Clear(); //コレクションのクリア

			while (DR.dRead(out name, out str, out num, out fnum))
			{
				if (name == "Level")level = num;
				if (name == "PatternNum") pattern_num = num;
				if (name == "ColorR") R = num;
				if (name == "ColorG") G = num;
				if (name == "ColorB")
				{
					B = num;
					color = Color.FromArgb(R, G, B);
					DataAdd(level, pattern_num, color);
				}

			}

			DR.Close();
			return true;
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データの書き込み
		/// </summary>
		/// <param name="Filename">ファイル名</param>
		/// <returns>結果</returns>
		public bool DataWrite(string Filename)
		{
			DataWrite DW = new DataWrite();

			if (DW.Open(Filename) == false) return false;

			DW.dString(":::LevelList Format Ver.1.00 :::");
			DW.dEnter();
			DW.dWrite("LevelListMax", Data.Count, 5);
			DW.dEnter();

			for (int i = 0; i < Data.Count; i++)
			{
				DW.dWrite("Level", Data[i].level, 10);
				DW.dWrite("PatternNum", Data[i].Pattern_num, 3);
				DW.dWrite("ColorR", Data[i].color.R, 5);
				DW.dWrite("ColorG", Data[i].color.G, 5);
				DW.dWrite("ColorB", Data[i].color.B, 5);
				DW.dEnter();
			}

			DW.Close();
			return true;
		}

		public void GetPatternColor(int index, out Color color, out int pattern)
		{
			Color[] ColorList = new Color[] { Color.Yellow, Color.Cyan, Color.Green, Color.Violet, Color.Purple, Color.White, Color.Blue, Color.Red };
			int ColorMax = ColorList.Length;
			int PatternMax = 11;

			color = ColorList[(index/PatternMax)%ColorMax];
			pattern = index % PatternMax + 1;
		}

		#endregion メソッド 終わり
	}


}
