using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ATSCommon;

namespace ATSTools
{
	public class SlantBase
	{
		private int _iStartPos;

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コンストラクタ
		/// </summary>
		public SlantBase()
		{
			Slant = new List<SlantArray>();
		}

		public int SlantMax
		{
			get { return Slant.Count; }
		}
		public class SlantArray
		{
			public float angle; //ななめ領域の単位長さ当たりの増減値 直線では1.00　45度ではROOT2=1.41421356
			public bool dir; //曲がる方向 TRUE:+ FALSE:-
			public float length; //長さ
			public int distance; //幅
			public int wid; //ななめ領域のずれ幅
			public int[] pos = new int[2]; //位置:START,END;
		}
		public List<SlantArray> Slant;

		#region 基本機能のpublic メソッド

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 新規のデータを作成するメソッド
		/// </summary>
		/// <returns></returns>
		public int AddNewSlantData()
		{
			SlantArray data = new SlantArray();
			Slant.Add(data);

			int index = Slant.IndexOf(data);
			return index;
		}

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// クラスのデータをコピーするメソッド
		/// </summary>
		/// <param name="des"></param>
		/// <param name="src"></param>
		public static void CopyData(SlantArray des, SlantArray src)
		{
			des.angle = src.angle;
			des.dir = src.dir;
			des.length = src.length;
			des.distance = src.distance;
			des.wid = src.wid;
			des.pos[c.START] = src.pos[c.START];
			des.pos[c.END] = src.pos[c.END];
		}

		#endregion

		//-------------------------------------------------------------------------------------------------------------------
		#region public メソッド 

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 折れ線データを新規で作成する
		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public void CreateSlant(int pos)
		{
			Slant.Clear();
			_iStartPos = pos;
			//int index = AddNewSlantData();

			//Slant[index].pos[c.START] = pos;
		}


		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 折れ線データを加える
		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// distance:距離(position) angle:距離から長さを割り出す比率 dir:折れる方向
		public bool AddSlant(int distance, float angle, bool dir)
		{
			float langth;
			if (SlantMax >= 10) return false;
			int index = AddNewSlantData();
			if (index == 0) Slant[index].pos[c.START] = _iStartPos;
			else Slant[index].pos[c.START] = Slant[index - 1].pos[c.END];
			
			langth = distance * angle;
			Slant[index].angle = angle;
			Slant[index].distance = distance;
			Slant[index].length = langth;
			Slant[index].pos[c.END] = Slant[index].pos[c.START] + distance;
			Slant[index].dir = dir;
			Slant[index].wid = (int)(distance * Math.Sqrt((double)angle * angle - 1) + 0.5);
			//Slant[index + 1].pos[START] = Slant[index].pos[END];
			
			return true;
		}

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 端部からの距離からSlantデータのindexを得る
		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 戻り値 Slant[]のインデックス番号
		//-------------------------------------------------------------------------------------------------------------------
		// sid:短部 len:短部からの長さ positiono[0]:始端側からの位置 positiono[1]:指定したsidからのwid値
		// position=NULLが指定されたら positionに値は代入されない
		public int GetSlantIndex(int sid, int len, int[] position)
		{
			int i;
			float length, angle;
			int pos, p, wid, w;

			if (sid == c.START)
			{
				length = (float)len; wid = 0;
				for (i = 0; i < SlantMax; i++)
				{
					if (length <= Slant[i].length)
					{
						angle = Slant[i].angle;
						p = (int)(length / angle + 0.5);
						w = (int)(p * Math.Sqrt((double)angle * angle - 1) + 0.5);
						pos = Slant[i].pos[c.START] + p;
						if (Slant[i].dir == true) wid += w; else wid -= w;
						if (position != null) { position[0] = pos; position[1] = wid; }
						return i;
					}
					else
					{
						length -= Slant[i].length;
						if (Slant[i].dir == true) wid += Slant[i].wid; else wid -= Slant[i].wid;
					}
				}
			}
			if (sid == c.END)
			{
				length = (float)len; wid = 0;
				for (i = SlantMax - 1; i >= 0; i--)
				{
					if (length <= Slant[i].length)
					{
						angle = Slant[i].angle;
						p = (int)(length / angle + 0.5);
						w = (int)(p * Math.Sqrt((double)angle * angle - 1) + 0.5);
						pos = Slant[i].pos[c.END] - p;
						if (Slant[i].dir == true) wid -= w; else wid += w;
						if (position != null) { position[0] = pos; position[1] = wid; }
						return i;
					}
					else
					{
						length -= Slant[i].length;
						if (Slant[i].dir == true) wid -= Slant[i].wid; else wid += Slant[i].wid;
					}
				}
			}
			return -1;
		}


		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 位置からSlantIndexを得る
		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public int GetSlantIndex(int pos)
		{
			int i;
			for (i = 0; i < SlantMax; i++)
			{
				if (Slant[i].pos[c.START] <= pos && Slant[i].pos[c.END] >= pos) return i;
			}

			return -1;
		}

		public int GetSlantIndexReverse(int pos)
		{
			for (int i = SlantMax - 1; i >= 0; i--)
			{
				if (Slant[i].pos[c.START] <= pos && Slant[i].pos[c.END] >= pos) return i;
			}
			return -1;
		}


		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 端部を移動する
		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// sid:端部 pos:短部からの長さ
		public bool MoveSidLen(int sid, int len)
		{
			float length, angle;
			int index;
			int[] arr = new int[2];

			if (sid == c.START)
			{
				if (len <= 0)
				{
					angle = Slant[0].angle;
					length = Slant[0].length;
					length += Math.Abs(len);
					Slant[0].length = length;
					Slant[0].distance = (int)(length / angle + 0.5);
					Slant[0].pos[c.START] = Slant[0].pos[c.END] - Slant[0].distance;
				}
				else
				{
					index = GetSlantIndex(c.START, Math.Abs(len), arr);
					if (index == -1) return false;
					length = (float)Math.Abs(len);
					angle = Slant[index].angle;
					for (int i = 0; i < index; i++)
					{
						length -= Slant[i].length;
					}
					Slant[index].length -= length;
					Slant[index].pos[c.START] = arr[0];
					Slant[index].distance = Slant[index].pos[c.END] - Slant[index].pos[c.START];
					if (Slant[index].length == 0) index++; //長さ０ならこのインデックスの折れ線を破棄
					//MoveMemory(&Slant[0],&Slant[index],sizeof(SlantBase)*(SlantMax-index));
					//SlantMax-=index;
					for (int i = 0; i < index; i++) Slant.RemoveAt(0);
				}
			}
			if (sid == c.END)
			{
				if (len >= 0)
				{
					index = SlantMax - 1;
					angle = Slant[index].angle;
					length = Slant[index].length;
					length += Math.Abs(len);
					Slant[index].length = length;
					Slant[index].distance = (int)(length / angle + 0.5);
					Slant[index].pos[c.END] = Slant[index].pos[c.START] + Slant[index].distance;
				}
				else
				{
					index = GetSlantIndex(c.END, Math.Abs(len), arr);
					if (index == -1) return false;
					length = (float)Math.Abs(len);
					angle = Slant[index].angle;
					for (int i = SlantMax - 1; i > index; i--)
					{
						length -= Slant[i].length;
					}
					Slant[index].length -= length;
					Slant[index].pos[c.END] = arr[0];
					Slant[index].distance = Slant[index].pos[c.END] - Slant[index].pos[c.START];
					if (Slant[index].length == 0) index--; //長さ０ならこのインデックスの折れ線を破棄
					//SlantMax=index+1;
					while (SlantMax > index + 1)
					{
						int end = Slant.Count - 1;
						Slant.RemoveAt(end);
						if (Slant.Count <= 0) break;
					}

				}
				angle = Slant[SlantMax - 1].angle;
				Slant[SlantMax - 1].wid = (int)(Slant[SlantMax - 1].distance * Math.Sqrt((double)angle * angle - 1) + 0.5);
			}

			return true;
		}


		////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 端部の位置を移動する
		////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public bool SetSidPos(int sid, int pos)
		{
			int index; double angle;

			if (sid == c.START)
			{
				if (Slant[SlantMax - 1].pos[c.END] < pos) return false;
				index = GetSlantIndex(pos);
				if (pos < Slant[0].pos[c.START]) index = 0;
				if (index == -1) return false;
				if (Slant[index].pos[c.END] == pos)
				{
					index++;
					if (Slant.Count <= index) index = Slant.Count - 1;
				}
				Slant[index].pos[c.START] = pos;
				Slant[index].distance = Slant[index].pos[c.END] - Slant[index].pos[c.START];
				Slant[index].length = Slant[index].distance * Slant[index].angle;
				if (index != 0)
				{
					//MoveMemory(&Slant[0],&Slant[index],sizeof(SlantBase)*(SlantMax-index));
					//SlantMax-=index;
					for (int i = 0; i < index; i++) Slant.RemoveAt(0);
				}
				angle = Slant[0].angle;
				Slant[0].wid = (int)(Slant[0].distance * Math.Sqrt((double)angle * angle - 1) + 0.5);
			}
			if (sid == c.END)
			{
				if (Slant[0].pos[c.START] > pos) return false;
				index = GetSlantIndexReverse(pos);
				
				if (pos > Slant[SlantMax - 1].pos[c.END]) index = SlantMax - 1;
				if (index == -1) return false;
				Slant[index].pos[c.END] = pos;
				Slant[index].distance = Slant[index].pos[c.END] - Slant[index].pos[c.START];
				Slant[index].length = Slant[index].distance * Slant[index].angle;
				//SlantMax=index+1;
				while (SlantMax > index + 1)
				{
					int end = Slant.Count - 1;
					Slant.RemoveAt(end);
					if (SlantMax <= 0) break;
				}
				angle = Slant[index].angle;
				Slant[index].wid = (int)(Slant[index].distance * Math.Sqrt((double)angle * angle - 1) + 0.5);
			}

			return true;
		}

		public int GetSidPos(int side)
		{
			if (side == c.START)
			{
				return Slant[0].pos[c.START];
			}
			else
			{
				return Slant[SlantMax - 1].pos[c.END];
			}
		}


		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 二つの折れ線領域を結合する
		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public bool Combin(SlantBase ctlSlant)
		{
			SlantBase Slant2=new SlantBase();
			int pos;
			int start = 0;

			for (int i = 0; i < ctlSlant.SlantMax; i++)
			{
				int index = Slant2.AddNewSlantData();
				SlantBase.CopyData(Slant2.Slant[index], ctlSlant.Slant[i]);
			}

			pos = Slant[SlantMax - 1].pos[c.END];

			if (!Slant2.SetSidPos(c.START, pos)) return false;

			if (Slant[SlantMax - 1].angle == Slant2.Slant[0].angle)
			{
				pos = Slant2.Slant[0].pos[c.END];
				SetSidPos(c.END, pos);
				start = 1;
			}

			/*
			int index = 0; int add = 0;
			index=SlantMax;
			for(i=start,add=0;i<Slant2.SlantMax;i++,index++){
				CopyMemory(&Slant[index],&(Slant2.Slant[i]),sizeof(CSlant::SlantBase));
				add++;
			}
			SlantMax+=add;
			*/

			for (int i = start; i < Slant2.SlantMax; i++)
			{
				Slant.Add(Slant2.Slant[i]);
			}

			return true;
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 折れ線データの分割
		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public bool DivideSlant_Position(int pos, SlantBase ctlSlant)
		{
			if (GetSlantIndex(pos) == -1) return false; //範囲外

			ctlSlant.Slant.Clear();
			for (int i = 0; i < SlantMax; i++)
			{
				int index = ctlSlant.AddNewSlantData();
				SlantBase.CopyData(ctlSlant.Slant[index], Slant[i]);
			}


			if (!SetSidPos(c.END, pos)) return false;

			if (!ctlSlant.SetSidPos(c.START, pos)) return false;

			return true;
		}


		public bool DivideSlant_Lenght(int sid, int len, SlantBase ctlSlant)
		{

			int[] pos = new int[2];
			int index;

			index = GetSlantIndex(sid, len, pos);
			if (index == -1) return false;

			if (!DivideSlant_Position(pos[0], ctlSlant)) return false;

			return true;
		}

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 端部からPositionまでの長さを得る
		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public int GetPosLength(int sid, int pos)
		{
			int index, i;
			float length;

			index = GetSlantIndex(pos);
			if (index == -1) return -1;
			length = 0;
			if (sid == c.START)
			{
				for (i = 0; i < index; i++) length += Slant[i].length;
				length += Math.Abs(pos - Slant[index].pos[c.START]) * Slant[index].angle;
			}
			if (sid == c.END)
			{
				for (i = SlantMax - 1; i > index; i--) length += Slant[i].length;
				length += Math.Abs(Slant[index].pos[c.END] - pos) * Slant[index].angle;
			}

			return (int)(length + 0.5);
		}




		#endregion
		//-------------------------------------------------------------------------------------------------------------------
	}
}
