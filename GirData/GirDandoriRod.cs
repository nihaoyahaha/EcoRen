using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

using ATSCommon;
using DataReadWrite;

namespace GirData
{
	public class GirDandoriRod
	{

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コンストラクタ
		/// </summary>
		public GirDandoriRod()
		{
			Data = new List<DataArray>();
			CreateUnDoMemory();
			SetEditTime();
		}

		public DataArray this[int index]
		{
			get
			{
				if (index < 0 || index >= Data.Count)
				{
					string Message = String.Format("GirDandoriRodで境界外のインデックスが指定されました。: index={0}", index);
					throw new ApplicationException(Message);
				}
				return Data[index];
			}
		}

		public int DataMax
		{
			get
			{
				return Data.Count;
			}
		}
		public List<DataArray> Data;

		public class DataArray
		{
			// --------------------------------------------------------------------------------------
			#region データ
			public int ID; //ID
			public int SpanID; //鉄筋の存在するスパンのID
			public int[] Position = new int[2]; //端部座標
			public int[] Link = new int[2]; //継手相手
			public int Length; //切り寸
			public int Strong; //強度
			public int Dm; //径
			public int Count; //鉄筋の本数
			public int ConstructionSection = 0;
			public RodCategorys Category = RodCategorys.Dandori;

			public NejiZairais NejiZairai = NejiZairais.Zairai;

			public bool bModify;

			public int RodFormNum {
				get
				{
					if (NejiZairai == NejiZairais.Zairai) return 1;
					else return 902;
				}
			}
			public int[] hatarakiarray
			{
				get
				{
					return new int[] { Length, 0, 0, 0, 0, 0, 0, 0 };
				}
			}
			#endregion
			// --------------------------------------------------------------------------------------

			#region メソッド

			/// <summary>
			/// 切寸を得る
			/// </summary>
			/// <returns></returns>
			public int SetLength()
			{
				Length = Position[c.END] - Position[c.START];

				return Length;
			}

			/// <summary>
			/// 端部の座標を設定する
			/// </summary>
			/// <param name="side"></param>
			/// <param name="position"></param>
			public void SetPosition(int side, int position)
			{
				if (side == c.START)
				{
					if (position >= Position[c.END]) return;
				}
				if (side == c.END)
				{
					if (position <= Position[c.START]) return;
				}
				Position[side] = position;
			}

			#endregion
		}
		public string LastEditTime = "0";


		public void SetEditTime()
		{
			DateTime time = DateTime.Now;
			LastEditTime= time.ToFileTime().ToString();
		}


		// -----------------------------------------------------------------------------------------------------------------
		// -----------------------------------------------------------------------------------------------------------------
		#region フィル操作

		/// <summary>
		/// データ書き出し
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool DataWrite(string Filename)
		{
			DataWrite Dw = new DataWrite();

			if (Dw.Open(Filename) == false) return false;

			Dw.dString(":::GirDandoriRod format Ver.1.00 :::");
			Dw.dEnter();
			Dw.dWrite("DataMax", DataMax, 5);
			Dw.dWrite("LastEditTime", LastEditTime, 20);
			Dw.dEnter();
			for (int i = 0; i < DataMax; i++)
			{
				Dw.dWrite("index", i, 5);
				Dw.dWrite("ID", Data[i].ID, 5);
				Dw.dWrite("SpanID", Data[i].SpanID, 5);
				Dw.dEnter();
				Dw.dWrite("StartPosition", Data[i].Position[c.START], 5);
				Dw.dWrite("EndPosition", Data[i].Position[c.END], 5);
				Dw.dEnter();
				Dw.dWrite("StartLink", Data[i].Link[c.START], 5);
				Dw.dWrite("EndLink", Data[i].Link[c.END], 5);
				Dw.dEnter();
				Dw.dWrite("Length", Data[i].Length, 5);
				Dw.dWrite("Strong", Data[i].Strong, 3);
				Dw.dWrite("Dm", Data[i].Dm, 3);
				Dw.dWrite("Count", Data[i].Count, 5);
				Dw.dEnter();
				Dw.dWrite("ConstructionSection", Data[i].ConstructionSection, 5);
				Dw.dEnter();
				Dw.dWrite("BoolModify", Data[i].bModify, 3);
				Dw.dEnter();
				Dw.dWrite("NejiZairai", (int)Data[i].NejiZairai, 3);
				Dw.dEnter();
				Dw.dWrite("RodCategory", (int)Data[i].Category, 3);
				Dw.dEnter();


			}

			Dw.Close();
			return true;
		}

		/// <summary>
		/// データ読み込み
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool DataRead(string Filename)
		{
			DataRead Dr = new DataRead();
			if (Dr.Open(Filename) == false) return false;

			string Name, str;
			int num; float fnum;

			int index = 0;

			Data.Clear();

			while (Dr.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "DataMax") for (int i = 0; i < num; i++) Data.Add(new DataArray());
				if (Name == "LastEditTime") LastEditTime = str;
				if (Name == "index") index = num;
				if (Name == "ID") Data[index].ID = num;
				if (Name == "SpanID") Data[index].SpanID = num;
				if (Name == "StartPosition") Data[index].Position[c.START] = num;
				if (Name == "EndPosition") Data[index].Position[c.END] = num;
				if (Name == "StartLink") Data[index].Link[c.START] = num;
				if (Name == "EndLink") Data[index].Link[c.END] = num;
				if (Name == "Length") Data[index].Length = num;
				if (Name == "Strong") Data[index].Strong = num;
				if (Name == "Dm") Data[index].Dm = num;
				if (Name == "Count") Data[index].Count = num;
				if (Name == "ConstructionSection") Data[index].ConstructionSection = num;
				if (Name == "NejiZairai") Data[index].NejiZairai = (NejiZairais)num;

				if (Name == "BoolModify") Data[index].bModify = num != 0;
				if (Name == "RodCategory") Data[index].Category = (RodCategorys)num;

			}

			Dr.Close();
			return true;
		}

		/// <summary>
		/// タイムスタンプを返す
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public long GetFileTime(string Filename)
		{
			DataRead Dr = new DataRead();
			if (Dr.Open(Filename) == false) return 0;

			string Name, str;
			int num; float fnum;

			long time = 0;

			while (Dr.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "LastEditTime")
				{
					long.TryParse(str, out time);
					break;
				}
			}

			Dr.Close();
			return time;
		}

		#endregion
		// -----------------------------------------------------------------------------------------------------------------
		// -----------------------------------------------------------------------------------------------------------------

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 新しいIDを返す
		/// </summary>
		/// <returns></returns>
		public int GetNewID()
		{
			int ID = 0;
			foreach (DataArray data in Data)
			{
				if (data.ID > ID) ID = data.ID;
			}

			ID++;

			return ID;
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// IDから鉄筋のインデックスを得る
		/// </summary>
		/// <param name="ID"></param>
		/// <returns></returns>
		public int GetRodIndex(int ID)
		{
			DataArray item = Data.Find(delegate(DataArray data)
			{
				return data.ID == ID;
			});
			if (item != null)
			{
				return Data.IndexOf(item);
			}
			else
			{
				return -1;
			}
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 継ぎ手を移動する (指定鉄筋の終端)
		/// </summary>
		/// <param name="rod"></param>
		/// <param name="move"></param>
		public void MoveJoint(DataArray rod, int move)
		{
			int link_rod_index = GetRodIndex(rod.Link[c.END]);
			if (link_rod_index == -1) return;
			DataArray Start = rod;
			DataArray End = Data[link_rod_index];

			Start.Position[c.END] += move;
			End.Position[c.START] += move;
			Start.SetLength();
			End.SetLength();
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 指定長さになるように、終端に継ぎ手を追加する
		/// </summary>
		/// <param name="rod"></param>
		/// <param name="length"></param>
		public void AddJoint(DataArray rod, int length, int LapLen)
		{
			int stLen = LapLen / 2;
			int edLen = LapLen - stLen;

			int cutpos = rod.Position[c.START] + length;
			GirDandoriRod.DataArray newRod = new GirDandoriRod.DataArray();
			GirDandoriRod.Copy(rod, newRod);
			newRod.ID = GetNewID();
			Data.Add(newRod);

			rod.Position[c.END] = cutpos;
			newRod.Position[c.START] = cutpos - LapLen;
			rod.SetLength();
			newRod.SetLength();
			rod.Link[c.END] = newRod.ID;
			newRod.Link[c.START] = rod.ID;

			int link_index = GetRodIndex(newRod.Link[c.END]);
			if (link_index!= -1)
			{
				Data[link_index].Link[c.START] = newRod.ID;
			}

		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 継ぎ手の削除
		/// </summary>
		/// <param name="rod"></param>
		public void DeleteJoint(DataArray rod)
		{
			int link_index = GetRodIndex(rod.Link[c.END]);
			if (link_index == -1) return;
			DataArray LinkRod = Data[link_index];

			rod.Position[c.END] = LinkRod.Position[c.END];
			rod.Link[c.END] = LinkRod.Link[c.END];
			rod.SetLength();
			Data.Remove(LinkRod);

			link_index = GetRodIndex(rod.Link[c.END]);
			if (link_index != -1)
			{
				Data[link_index].Link[c.START] = rod.ID;
			}

		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 集計用に本数を纏める
		/// </summary>
		public void DoMatomeForSumAdd()
		{
			for (int rod1 = 0; rod1 < DataMax - 1; rod1++)
			{
				if (Data[rod1].Count == 0) continue;
				for (int rod2 = rod1 + 1; rod2 < DataMax; rod2++)
				{
					if (Data[rod2].Count == 0) continue;
					if (DMFS_sub(rod1, rod2))
					{
						Data[rod1].Count += Data[rod2].Count;
						Data[rod2].Count = 0;
					}
				}
			}

		}

		public bool DMFS_sub(int rod1, int rod2)
		{
			if (Data[rod1].Dm != Data[rod2].Dm) return false;
			if (Data[rod1].Strong != Data[rod2].Strong) return false;
			if (Data[rod1].Length != Data[rod2].Length) return false;
			//if ((Data[rod1].Link[c.START] > 0) != (Data[rod2].Link[c.START] > 0)) return false;
			if ((Data[rod1].Link[c.END] > 0) != (Data[rod2].Link[c.END] > 0)) return false;
			if (Data[rod1].ConstructionSection != Data[rod2].ConstructionSection) return false;
			if (Data[rod1].NejiZairai != Data[rod2].NejiZairai) return false;
			if (Data[rod1].Category != Data[rod2].Category) return false;

			return true;
		}


		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コピー
		/// </summary>
		/// <param name="src"></param>
		/// <param name="des"></param>
		static public void Copy(DataArray src, DataArray des)
		{
			des.ID = src.ID;
			des.SpanID = src.SpanID;
			for (int side = c.START; side <= c.END; side++)
			{
				des.Position[side] = src.Position[side];
				des.Link[side] = src.Link[side];
			}
			des.Length = src.Length;
			des.Strong = src.Strong;
			des.Dm = src.Dm;
			des.Count = src.Count;
			des.ConstructionSection = src.ConstructionSection;
			des.bModify = src.bModify;
			des.NejiZairai = src.NejiZairai;
			des.Category = src.Category;

		}


		#region UnDo関連

		private List<DataArray>[] _UndoData = null;
		private int _UndoCount;

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// UnDo用データ領域の作成
		/// </summary>
		public void CreateUnDoMemory()
		{
			if (_UndoData == null) _UndoData = new List<DataArray>[5];
			for (int i = 0; i < 5; i++)
			{
				_UndoData[i] = new List<DataArray>();
			}
			_UndoCount = 0;
		}

		public void NullUndoMemory()
		{
			_UndoData = null;
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 鉄筋のメモリーをコピーする
		/// </summary>
		/// <param name="data1"></param>
		/// <param name="data2"></param>
		private void CopyRodMemory(List<DataArray> data1, List<DataArray> data2)
		{
			data1.Clear();
			for (int n = 0; n < data2.Count; n++)
			{
				DataArray dt = new DataArray();
				CopyRodMemorySub(dt, data2[n]);
				data1.Add(dt);
			}
		}

		private void CopyRodMemorySub(DataArray data1, DataArray data2)
		{
			Copy(data2, data1);
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// Undoの実行
		/// </summary>
		/// <param name="mode"></param>
		public void DoUndo(int mode)
		{
			if (mode == 0)
			{
				if (_UndoCount >= 5)
				{
					int i;
					for (i = 0; i < 4; i++)
					{
						CopyRodMemory(_UndoData[i], _UndoData[i + 1]);
					}
					CopyRodMemory(_UndoData[_UndoCount - 1], Data);
				}
				else
				{
					CopyRodMemory(_UndoData[_UndoCount], Data);
					_UndoCount++;
				}
			}
			if (mode == 1)
			{
				if (_UndoCount <= 0) return;
				CopyRodMemory(Data, _UndoData[_UndoCount - 1]);
				_UndoCount--;
			}
		}


		#endregion UnDo関連 終わり

	
	}
}
