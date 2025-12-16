using System;
using System.Collections.Generic;

using System.Text;

namespace ATSCommon
{
	/// <summary>
	/// 鉄筋名のクラス
	/// </summary>
	public class RodNameList
	{
		public RodNameList()
		{
			RodList = new int[12];
			RodList[0] = 10;
			RodList[1] = 13;
			RodList[2] = 16;
			RodList[3] = 19;
			RodList[4] = 22;
			RodList[5] = 25;
			RodList[6] = 29;
			RodList[7] = 32;
			RodList[8] = 35;
			RodList[9] = 38;
			RodList[10] = 41;
			RodList[11] = 51;
		}
		public int[] RodList;

		/// <summary>
		/// 鉄筋のインデックスを返す
		/// </summary>
		/// <param name="Dm">鉄筋径</param>
		/// <returns>インデックス</returns>
		public int GetRodIndex(int Dm)
		{
			for (int i = 0; i < 12; i++) if (RodList[i] == Dm) return i;
			return -1;
		}
	}

	/// <summary>
	/// 配筋パターンの作成
	/// </summary>
	public class MakeRodPattern
	{
		public void GetPattern(int gridnum, int rodnum, out bool[] arr)
		{
			int i;
			double wid;
			int index;

			arr = new bool[gridnum + 3];

			for (i = 0; i < gridnum + 3; i++) arr[i] = false;

			if (rodnum != 1)
			{
				wid = (double)gridnum / (double)(rodnum - 1);
				for (i = 0; i < rodnum; i++)
				{
					index = (int)(wid * i);
					if (index == gridnum) index--;
					arr[index] = true;
				}
			}
			else
			{
				arr[0] = true;
			}
		}

		public void GetLimitedPattern(int gridnum, bool[] limit_arr, int rodnum, out bool[] arr)
		{
			arr = new bool[gridnum];
			if (limit_arr.Length < gridnum) return;
			int wid_num=0;
			for (int i = 0; i < gridnum; i++)
			{
				if (limit_arr[i]) wid_num++;
			}
			bool[] myarr;
			GetPattern(wid_num, rodnum, out myarr);
			int co=0;
			for (int i = 0; i < gridnum; i++)
			{
				if (limit_arr[i] == false)
				{
					arr[i] = false;
				}
				else
				{
					if (myarr[co++]) arr[i] = true; else arr[i] = false;
				}
			}
		}

		public void Disp(bool[] flg)
		{
			string str;
			str = "";

			foreach (bool f in flg)
			{
				str += (f ? 1 : 0).ToString()+" ";
			}
			System.Windows.Forms.MessageBox.Show(str);
		}
	}


	/// <summary>
	/// データ受け渡し用クラス
	/// </summary>
	public class RodInformation
	{
		public RodInformation() { }
		public RodInformation(int dm, int strong, int nm)
		{
			Dm = dm; Strong = strong; num = nm;
		}
		public int Dm;
		public int Strong;
		public int num;
	}


	/// <summary>
	/// リストの名前などを比較するクラス
	/// </summary>
	public class NameCompare
	{
		public int Comparer(string source1, string source2)
		{
			bool mode = true;
			char[]list=new char[]{'0','1','2','3','4','5','6','7','8','9'};
			int start1=0, start2=0;
			int num1, num2;
			string str1, str2;
			int id; int result;

			do{
				if (mode) //文字列の比較
				{
					id = source1.IndexOfAny(list, start1);
					if (id == -1) id = source1.Length;
					str1=source1.Substring(start1, id - start1);
					start1 = id;
					id = source2.IndexOfAny(list, start2);
					if (id == -1) id = source2.Length;
					str2 = source2.Substring(start2, id - start2);
					start2 = id;
					result = String.Compare(str1, str2);
					if (result != 0) return result;

					mode = false;
				}
				else //数値の比較
				{
					id = IndexOfUnAny(source1, list, start1);
					str1 = source1.Substring(start1, id - start1);
					start1 = id;
					id = IndexOfUnAny(source2, list, start2);
					str2 = source2.Substring(start2, id - start2);
					start2 = id;
					int.TryParse(str1, out num1);
					int.TryParse(str2, out num2);
					if (num1 != num2) return num1 - num2;

					mode = true;
				}


			}while(start1<source1.Length || start2<source2.Length);
			return 0;
		}

		private int IndexOfUnAny(string target, char[] list, int start)
		{
			for (int i = start; i < target.Length; i++)
			{
				bool find = false;
				foreach (char c in list)
				{
					if (target[i] == c) { find = true; break; }
				}
				if (find == false) return i;
			}

			return target.Length;
		}

	}
}
