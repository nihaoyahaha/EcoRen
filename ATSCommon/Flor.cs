using System;
using System.Collections.Generic;

using System.Text;
using DataReadWrite;

namespace ATSCommon
{
	public class Flor
	{
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コンストラクタ
		/// </summary>
		public Flor(int num)
		{
			Data = new DataArray[num];
			for (int i = 0; i < num; i++) Data[i] = new DataArray();
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データアクセスのためのインデクサ
		/// </summary>
		/// <param name="index"></param>
		/// <returns></returns>
		public DataArray this[int index]
		{
			get
			{
				if (index < 0 || index >= DataMax)
				{
					string mess = String.Format("階のインデックス {0} は不正です。\n\n", index);
					mess += "この現象をシステムの開発元にご報告ください。 (有)ATS 戸野塚";
					throw new ApplicationException(mess);
				}
				return Data[index];
			}
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データ
		/// </summary>
		public int DataMax;
		public DataArray[] Data;
		public class DataArray
		{
			//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
			public string Name;
			public int Level;
			public int Fc = 36; //コンクリート強度
								//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// フロアデータの読み込み
		/// </summary>
		/// <param name="Filename">ファイルパス</param>
		/// <returns>ファイルが開ければ真</returns>
		public bool ReadFlor(string Filename)
		{
			DataRead DR = new DataRead();
			if (DR.Open(Filename) == false)
			{
				return false;
			}

			string name=null, str=null;
			int num = 0; float fnum = 0F;
			int index=0;
			while (DR.dRead(out name, out str, out num, out fnum))
			{
				if (name == "FlorLevelMax") DataMax = num;
				if (name == "Num") index = num;
				if (name == "Name") Data[index].Name = str;
				if (name == "Level") Data[index].Level = num;
				if (name == "Fc") Data[index].Fc = num;
			}
			DR.Close();
			return true;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// フロアデータの保存
		/// </summary>
		/// <param name="Filename">ファイルパス</param>
		/// <returns>ファイルが開ければ真</returns>
		public bool WriteFlor(string Filename)
		{
			DataWrite DW = new DataWrite();
			if (DW.Open(Filename) == false)
			{
				return false;
			}

			DW.dString(":: FlorLevel format Version 1.01 ::");	DW.dEnter();
			DW.dWrite("FlorLevelMax", DataMax, 5); DW.dEnter();
			for (int i = 0; i < DataMax; i++)
			{
				DW.dString("+++");
				DW.dWrite("Num", i, 3);
				DW.dWrite("Name", Data[i].Name, 10);
				DW.dWrite("Level", Data[i].Level, 10);
				DW.dWrite("Fc", Data[i].Fc, 10);
				DW.dEnter();
			}

			DW.Close();
			return true;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// フロア名からフロアのインデックスを返す
		/// </summary>
		/// <param name="florname">探すフロア名</param>
		/// <returns>フロアのインデックス</returns>
		public int GetFlorIndex(string florname)
		{
			for (int i = 0; i < DataMax; i++) if (Data[i].Name == florname) return i;
			return -1;
		}

	}
}
