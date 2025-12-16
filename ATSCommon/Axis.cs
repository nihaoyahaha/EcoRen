using System;
using System.Collections.Generic;

using System.Text;
using DataReadWrite;

namespace ATSCommon
{
	public class Axis
	{
		//コンストラクタ
		public Axis(int ArrayMax)
		{
			Data = new DataArray[ArrayMax];
			for (int i = 0; i < ArrayMax; i++) Data[i] = new DataArray();
			DataMax = 0;
		}

		//インデクサ
		public DataArray this[int index]
		{
			get
			{
				if (index < 0 || index >= DataMax)
				{
					string mess = String.Format("軸のインデックス {0} は不正です。\n\n", index);
					mess += "指定の階に相当する軸を見つけられない可能性があります。\n";
					mess += "この現象をシステムの開発元にご報告ください。 (有)ATS 戸野塚";
					throw new ApplicationException(mess);
				}
				return Data[index];
			}
		}


		//------------------------------------------------------------------------------------------------------------------------
		#region データ部分

		public int DataMax;
		public DataArray[] Data;
		public class DataArray
		{
			public DataArray()
			{
				for (int i = 0; i < 2; i++)
				{
					for (int j = 0; j < c.AXI_MAX; j++)
					{
						Line[i, j] = new BasicAxisLineBase();
					}
				}
			}

			public int state; //軸の状態 0:通常　-1:削除
			public string AxisName; //軸名称
			public int[] LineNum=new int[2]; //軸の本数[X-Y]

			public class BasicAxisLineBase
			{
				public string Name; //軸の名前
				public int Distance; //前の軸からの軸間距離
			}
			public BasicAxisLineBase[,] Line = new BasicAxisLineBase[2, c.AXI_MAX]; // 軸[X-Y][軸の本数]

		}
		#endregion データ部分 終わり
		//------------------------------------------------------------------------------------------------------------------------


		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データの読み込み
		/// </summary>
		/// <param name="Filename">ファイルのパス</param>
		/// <returns>結果</returns>
		public bool DataRead(string Filename)
		{
			DataRead DR = new DataRead();
			if (DR.Open(Filename) == false) return false;

			string name, str; int num; float fnum;
			int AxisNum=0,divide=0,No=0;

			while (DR.dRead(out name, out str, out num, out fnum))
			{
				if (name == "AxisDataMax") DataMax = num; //リストの最大値

				if (name == "Number") AxisNum = num;
				if (name == "AxisName") Data[AxisNum].AxisName = str;
				if (name == "LineNumX") Data[AxisNum].LineNum[c.X] = num;
				if (name == "LineNumY") Data[AxisNum].LineNum[c.Y] = num;
				if (name == "State") Data[AxisNum].state = num;

				if (name == "Divide") divide = num;

				if (name == "No.") No = num;

				if (name == "Name") Data[AxisNum].Line[divide, No].Name = str;
				if (name == "Distance") Data[AxisNum].Line[divide, No].Distance = num;
			}

			DR.Close();
			return true;
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データの書き込み
		/// </summary>
		/// <param name="Filename">ファイルのパス</param>
		/// <returns>結果</returns>
		public bool DataWrite(string Filenmae)
		{
			DataWrite DW = new DataWrite();
			if (DW.Open(Filenmae) == false) return false;

			int AxisDataMax = 0;
			AxisDataMax = 0;
			for (int num = 0; num < DataMax; num++)
			{
				if (Data[num].state != -1) AxisDataMax++;
			}


			DW.dString(":: Axis Data Format Version 1.00 ::");
			DW.dEnter();

			DW.dWrite("AxisDataMax", AxisDataMax, 5); DW.dEnter();

			int count = 0;
			for (int num = 0; num < DataMax; num++)
			{
				if (Data[num].state == -1) continue; //削除フラグがある場合は保存しない

				DW.dString("+++");
				DW.dWrite("Number", count, 10);
				DW.dWrite("AxisName", Data[num].AxisName, 10);
				DW.dWrite("LineNumX", Data[num].LineNum[c.X], 5);
				DW.dWrite("LineNumY", Data[num].LineNum[c.Y], 5);
				DW.dWrite("State", Data[num].state, 5);
				DW.dEnter();

				for (int divide = c.X; divide <= c.Y; divide++)
				{
					DW.dString("---"); DW.dWrite("Divide", divide, 1); DW.dEnter();
					for (int i = 0; i < Data[num].LineNum[divide]; i++)
					{
						DW.dWrite("No.", i, 3);
						DW.dWrite("Name    ", Data[num].Line[divide, i].Name, 10);
						DW.dWrite("Distance", Data[num].Line[divide, i].Distance, 10);
						DW.dEnter();
					}
				}
				count++;
			}

			DW.Close();
			return true;
		}



		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// フロア名から軸のインデックスを得る
		/// </summary>
		/// <param name="Flor">フロア名称</param>
		/// <returns>インデックス</returns>
		public int GetAxisIndex(string Flor)
		{
			for (int i = 0; i < DataMax; i++)
			{
				if (Data[i].AxisName == Flor) return i;
			}

			return -1;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// フロア名から軸のインデックスを得る。なければ、下のフロアのものを返す
		/// </summary>
		/// <param name="florname">フロア名称</param>
		/// <param name="CFlor">フロアのクラス</param>
		/// <returns>インデックス</returns>
		public int GetAxisIndex(string florname, Flor CFlor)
		{
			string fl; int f;
			f = CFlor.GetFlorIndex(florname);
			if (f == -1)
			{
				return -1;
			}
			do
			{
				fl = CFlor[f].Name;
				for (int i = 0; i < DataMax; i++) if (Data[i].AxisName == fl) return i;
				f--;
			} while (f >= 0);

			return -1;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 軸の名前から、LINEのインデックスを得る
		/// </summary>
		/// <param name="index">軸面のインデックス</param>
		/// <param name="dir">ラインの方向</param>
		/// <param name="name">ラインの名前</param>
		/// <returns>ラインのインデックス</returns>
		public int GetAxisLineIndex(int index, int dir, string name)
		{
			if (index == -1) return -1;
			for (int i = 0; i < Data[index].LineNum[dir]; i++)
			{
				if (name == Data[index].Line[dir, i].Name) return i;
			}
			return -1;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 座標から一番近い軸を得る
		/// </summary>
		/// <param name="axIndex">軸のインデックス</param>
		/// <param name="Dir">方向</param>
		/// <param name="pos">座標</param>
		/// <returns>ラインのインデックス</returns>
		public int GetNearAxis(int axIndex,int Dir, int pos)
		{
			int min = 0;
			int line = 0;
			for (int i = 0; i < Data[axIndex].LineNum[Dir]; i++)
			{
				int sa=Math.Abs(Data[axIndex].Line[Dir,i].Distance-pos);
				if (sa < min || i == 0)
				{
					min = sa; line = i;
				}
			}
			return line;
		}

		/// <summary>
		/// コピー
		/// </summary>
		/// <param name="src"></param>
		/// <param name="dec"></param>
		static public void Copy(DataArray src, DataArray dec)
		{
			dec.AxisName = src.AxisName;
			dec.state = src.state;
			for (int div = c.X; div <= c.Y; div++)
			{
				dec.LineNum[div] = src.LineNum[div];
				for (int ax = 0; ax < src.LineNum[div]; ax++)
				{
					dec.Line[div, ax].Distance = src.Line[div, ax].Distance;
					dec.Line[div, ax].Name = src.Line[div, ax].Name;
				}
			}
		}
	}
}
