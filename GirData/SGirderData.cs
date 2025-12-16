using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Drawing;
using ATSCommon;
using DataReadWrite;

namespace GirData
{
	/// <summary>
	/// 梁エディターのデータクラス
	/// </summary>
	public enum JointTypes { Lap = 0, Assetsu = 1, Ace = 2, Epoch = 3, Boltops = 4, TopsJoint = 5, Yousetsu = 6, EGJoint = 7 }
	public enum SideTypes { Straight = 0, Anchor_down = 1, Anchor_up = 2, Hook_down = 3, Hook_up = 4, AnchorHook_down = 5, AnchorHook_up = 6, Plate = 7, THead = 8, EGPlate = 9 }
	public enum LocationTypes { Absolute = 0, Relative = 1 }
	/// <summary>
	/// 鉄筋の方向（軸のDirection）
	/// </summary>
	public enum GirderDirectios { X = 0, Y = 1, Slant = 2, Empty = -1 }


	public enum RodForms
	{
		Empty = 0,
		Straight = 1, SingleAnchor = 2, SingleHook = 3, SinglePlate = 4, SingleTH = 5, SingleAnchorHook = 6,
		DoubleAnchor = 7,
		Anchor_Hook = 8,
		Anchor_AnchorHook = 9, Anchor_Plate = 10, Anchor_TH = 11, DoubleAnchor_At = 12,
		Anchor_Hook_At = 13, Anchor_AnchorHook_At = 14,
		DoubleHook = 15, Hook_AnchorHook = 16, Hook_Plate = 17, Hook_TH = 18, DoubleHook_At = 19,
		Hook_AnchorHook_At = 20, DoubleAnchorHook = 21, AnchorHook_Plate = 22, DoublePlate = 23,
		Plate_TH = 24, DoubleTH = 25
	}

	public enum RodStrongs { D = 1, DD = 2, N = 3, NN = 4 }
	public enum ParameterDirections { Left = 0, Right = 1 }

	public enum GirderCategorys { Uwa = 0, Shita = 1, Hara = 2, Hojo = 3, Dandori = 4 }

	public class GirderRod0
	{
		#region 構成データ

		/// <summary>
		/// インデクサ
		/// </summary>
		/// <param name="index"></param>
		/// <returns></returns>
		public Rod0 this[int index]
		{
			get
			{
				if (index < 0 || index >= Data.Count)
				{
					string message = String.Format("GirderRodクラスで強化以外のインデックスが指定されました。:{0}", index);
					throw new ApplicationException(message);
				}
				return Data[index];
			}
		}

		/// <summary>
		/// データリスト
		/// </summary>
		public List<Rod0> Data = new List<Rod0>();

		public LocationTypes LocationType = LocationTypes.Absolute;

		/// <summary>
		/// 方向
		/// </summary>
		public GirderDirectios AxDirection = GirderDirectios.Empty;

		/// <summary>
		/// 通り芯名
		/// </summary>
		public string strAxisLineName = "";



		#endregion

		// □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
		#region メソッド
		/// <summary>
		/// 新しいIDを返す
		/// </summary>
		/// <returns></returns>
		public int GetNewID()
		{
			int ID = 0;
			for (int i = 0; i < Data.Count; i++)
			{
				if (Data[i].ID > ID) ID = Data[i].ID;
			}
			ID++;
			return ID;
		}

		/// <summary>
		/// 指定のIDからインデックスを返す
		/// </summary>
		/// <param name="ID"></param>
		/// <returns></returns>
		public int GetIndex(int ID)
		{
			Rod0 item = Data.Find(delegate(Rod0 data)
			{
				return data.ID == ID;
			});
			if (item != null)
			{
				return Data.IndexOf(item);
			}
			return -1;
		}

		/// <summary>
		/// インデックスを終端から並び替える
		/// </summary>
		public void SortRight()
		{
			foreach (Rod0 rod in Data)
			{
				int count = 1;
				int index = GetIndex(rod.Side[c.END].LinkID);
				if (index == -1)
				{
					rod.sortnum = count++;
					index = GetIndex(rod.Side[c.START].LinkID);
					if (index != -1)
					{
						do
						{
							Data[index].sortnum = count++;
							index = GetIndex(Data[index].Side[c.START].LinkID);
						} while (index != -1);
					}
				}
			}

			Data.Sort(delegate(Rod0 rod1, Rod0 rod2)
			{
				if (rod1.Column != rod2.Column) return rod1.Column - rod2.Column;
				return rod1.sortnum - rod2.sortnum;
			});
		}

		/// <summary>
		/// インデックスを始端から並び替える
		/// </summary>
		public void SortLeft()
		{
			foreach (Rod0 rod in Data)
			{
				int count = 1;
				int index = GetIndex(rod.Side[c.START].LinkID);
				if (index == -1)
				{
					rod.sortnum = count++;
					index = GetIndex(rod.Side[c.END].LinkID);
					if (index != -1)
					{
						do
						{
							Data[index].sortnum = count++;
							index = GetIndex(Data[index].Side[c.END].LinkID);
						} while (index != -1);
					}
				}
			}

			Data.Sort(delegate(Rod0 rod1, Rod0 rod2)
			{
				if (rod1.Column != rod2.Column) return rod1.Column - rod2.Column;
				return rod1.sortnum - rod2.sortnum;
			});
		}


		/// <summary>
		/// データの書き出し
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		/*
		public bool DataWrite(string Filename, List<int> Body, List<int> Guide)
		{
			DataWrite Dw = new DataWrite();
			if (Dw.Open(Filename) == false) return false;


			Dw.dString("::: SGirderRodDataFormat Ver 1.00 :::");
			Dw.dEnter();
			Dw.dWrite("LocationType", (int)LocationType, 3);
			Dw.dEnter();

			Dw.dWrite("DataMax", Data.Count, 5);
			Dw.dEnter();
			for (int index = 0; index < Data.Count; index++)
			{
				Dw.dWrite("Index", index, 5);
				Dw.dWrite("ID", Data[index].ID, 5);
				Dw.dWrite("Dm", Data[index].Dm, 3);
				Dw.dWrite("Strong", (int)Data[index].Strong, 3);
				Dw.dWrite("Count", Data[index].Count, 5);
				Dw.dWrite("Length", Data[index].Length, 5);
				Dw.dEnter();
				Dw.dWrite("Column", Data[index].Column, 3);
				Dw.dWrite("Precise", Data[index].Precise, 3);
				Dw.dWrite("ParameterDirection", (int)Data[index].ParameterDirection, 3);
				Dw.dWrite("RodForm", (int)Data[index].RodForm, 5);
				Dw.dEnter();
				for (int i = 0; i < 8; i++)
				{
					Dw.dWrite("count", i, 3);
					Dw.dWrite("HatarakyArray", Data[index].HatarakiArray[i], 5);
				}
				Dw.dEnter();
				Dw.dWrite("HatarakiReverse", Data[index].bHatarakiReverse, 5);
				Dw.dEnter();

				for (int side = c.START; side <= c.END; side++)
				{
					Dw.dWrite("Side", side, 3);
					Dw.dWrite("LinkID", Data[index].Side[side].LinkID, 5);
					Dw.dWrite("JointType", (int)Data[index].Side[side].JointType, 5);
					Dw.dWrite("SideType", (int)Data[index].Side[side].SideType, 5);
					Dw.dWrite("SideLength", (int)Data[index].Side[side].length, 5);
					Dw.dWrite("CutSide", Data[index].Side[side].CutSide, 3);
					Dw.dWrite("Position", Data[index].Side[side].position, 5); //PositionHoldより前に書き出す:PositionHold==falseでないと読み込みを適用できない
					Dw.dWrite("PositionHold", Data[index].Side[side].PositionHold, 3); //Positionよりも後に書き出す
					Dw.dEnter();
				}

			}

			Dw.dWrite("BodyPointMax", Body.Count, 5);
			Dw.dEnter();
			for (int co = 0; co < Body.Count; co++)
			{
				Dw.dWrite("co", co, 5);
				Dw.dWrite("BodyPoint", Body[co], 5);
				Dw.dEnter();
			}
			Dw.dWrite("GuidePointMax", Guide.Count, 5);
			Dw.dEnter();
			for (int co = 0; co < Guide.Count; co++)
			{
				Dw.dWrite("co", co, 5);
				Dw.dWrite("GuidePoint", Guide[co], 5);
				Dw.dEnter();
			}


			Dw.Close();
			return true;
		}
		*/

		/// <summary>
		/// データの書き出し
		/// </summary>
		public bool DataWrite(string Filename, List<int> Body, List<int> Guide,
			List<AxisGuide> AxisGuides, List<LabelGuide> LabelGuides, List<LabelTip> LabelTips)
		{
			DataWrite Dw = new DataWrite();
			if (Dw.Open(Filename) == false) return false;


			Dw.dString("::: SGirderRodDataFormat Ver 1.00 :::");
			Dw.dEnter();
			Dw.dWrite("LocationType", (int)LocationType, 3);
			Dw.dWrite("Direction", (int)AxDirection, 5);
			Dw.dWrite("AxisLineName", strAxisLineName, 10);
			Dw.dEnter();

			Dw.dWrite("DataMax", Data.Count, 5);
			Dw.dEnter();
			for (int index = 0; index < Data.Count; index++)
			{
				Dw.dWrite("Index", index, 5);
				Dw.dWrite("ID", Data[index].ID, 5);
				Dw.dWrite("Dm", Data[index].Dm, 3);
				Dw.dWrite("Strong", (int)Data[index].Strong, 3);
				Dw.dWrite("Count", Data[index].Count, 5);
				Dw.dWrite("Length", Data[index].Length, 5);
				Dw.dEnter();
				Dw.dWrite("Column", Data[index].Column, 3);
				Dw.dWrite("Precise", Data[index].Precise, 3);
				Dw.dWrite("ParameterDirection", (int)Data[index].ParameterDirection, 3);
				Dw.dWrite("RodForm", (int)Data[index].RodForm, 5);
				Dw.dEnter();
				for (int i = 0; i < 8; i++)
				{
					Dw.dWrite("count", i, 3);
					Dw.dWrite("HatarakyArray", Data[index].HatarakiArray[i], 5);
				}
				Dw.dEnter();
				Dw.dWrite("HatarakiReverse", Data[index].bHatarakiReverse, 5);
				Dw.dEnter();

				for (int side = c.START; side <= c.END; side++)
				{
					Dw.dWrite("Side", side, 3);
					Dw.dWrite("LinkID", Data[index].Side[side].LinkID, 5);
					Dw.dWrite("JointType", (int)Data[index].Side[side].JointType, 5);
					Dw.dWrite("SideType", (int)Data[index].Side[side].SideType, 5);
					Dw.dWrite("SideLength", (int)Data[index].Side[side].length, 5);
					Dw.dWrite("CutSide", Data[index].Side[side].CutSide, 3);
					Dw.dWrite("Position", Data[index].Side[side].position, 5); //PositionHoldより前に書き出す:PositionHold==falseでないと読み込みを適用できない
					Dw.dWrite("PositionHold", Data[index].Side[side].PositionHold, 3); //Positionよりも後に書き出す
					Dw.dEnter();
				}

			}

			Dw.dWrite("BodyPointMax", Body.Count, 5);
			Dw.dEnter();
			for (int co = 0; co < Body.Count; co++)
			{
				Dw.dWrite("co", co, 5);
				Dw.dWrite("BodyPoint", Body[co], 5);
				Dw.dEnter();
			}
			Dw.dWrite("GuidePointMax", Guide.Count, 5);
			Dw.dEnter();
			for (int co = 0; co < Guide.Count; co++)
			{
				Dw.dWrite("co", co, 5);
				Dw.dWrite("GuidePoint", Guide[co], 5);
				Dw.dEnter();
			}

			Dw.dWrite("AxisPointMax", AxisGuides.Count, 5);
			Dw.dEnter();
			for (int co = 0; co < AxisGuides.Count; co++)
			{
				Dw.dWrite("co", co, 5);
				Dw.dWrite("AxisPoint", AxisGuides[co].point, 5);
				Dw.dWrite("AxisName", AxisGuides[co].Name, 5);
				Dw.dEnter();
			}
			Dw.dWrite("LabelPointMax", LabelGuides.Count, 5);
			Dw.dEnter();
			for (int co = 0; co < LabelGuides.Count; co++)
			{
				Dw.dWrite("co", co, 5);
				Dw.dWrite("LabelPoint", LabelGuides[co].point, 5);
				Dw.dWrite("LabelName", LabelGuides[co].Name, 5);
				Dw.dEnter();
			}
			Dw.dWrite("LabelTipPointMax", LabelTips.Count, 5);
			Dw.dEnter();
			for (int co = 0; co < LabelTips.Count; co++)
			{
				Dw.dWrite("co", co, 5);
				Dw.dWrite("LabelTipPoint", LabelTips[co].point, 5);
				Dw.dWrite("LabelTipColumn", LabelTips[co].Column, 5);
				Dw.dWrite("LabelTipName", LabelTips[co].Name, 5);
				Dw.dEnter();
			}


			Dw.Close();
			return true;
		}

		/// <summary>
		/// データの書き出し
		/// </summary>
		public bool DataWrite(string Filename, List<int> Body, List<int> Guide)
		{
			List<AxisGuide> AxisGuides = new List<AxisGuide>();
			List<LabelGuide> LabelGuides = new List<LabelGuide>();
			List<LabelTip> LabelTips = new List<LabelTip>();

			return DataWrite(Filename, Body, Guide, AxisGuides, LabelGuides, LabelTips);
		}

		/// <summary>
		/// データの読み込み
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool DataRead(string Filename, List<int> Body, List<int> Guide)
		{
			DataRead Dr = new DataRead();
			if (Dr.Open(Filename) == false) return false;

			string Name, str; int num; double fnum;

			Data.Clear();
			Body.Clear();
			Guide.Clear();

			int index = 0, count = 0, side = 0;
			while (Dr.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "LocationType") LocationType = (LocationTypes)num;

				if (Name == "DataMax") for (int i = 0; i < num; i++) { Data.Add(new Rod0()); }
				if (Name == "Index") index = num;
				if (Name == "ID") Data[index].ID = num;
				if (Name == "Dm") Data[index].Dm = num;
				if (Name == "Strong") Data[index].Strong = (RodStrongs)num;
				if (Name == "Count") Data[index].Count = num;
				if (Name == "Length") Data[index].Length = num;
				if (Name == "Column") Data[index].Column = num;
				if (Name == "Precise") Data[index].Precise = num != 0;
				if (Name == "ParameterDirection") Data[index].ParameterDirection = (ParameterDirections)num;
				if (Name == "RodForm") Data[index].RodForm = (RodForms)num;

				if (Name == "count") count = num;
				if (Name == "HatarakyArray") Data[index].HatarakiArray[count] = num;
				if (Name == "HatarakiReverse") Data[index].bHatarakiReverse = num != 0;

				if (Name == "Side") side = num;
				if (Name == "LinkID") Data[index].Side[side].LinkID = num;
				if (Name == "JointType") Data[index].Side[side].JointType = (JointTypes)num;
				if (Name == "SideType") Data[index].Side[side].SideType = (SideTypes)num;
				if (Name == "SideLength") Data[index].Side[side].length = num;
				if (Name == "CutSide") Data[index].Side[side].CutSide = num != 0;
				if (Name == "Position") Data[index].Side[side].position = num;
				if (Name == "PositionHold") Data[index].Side[side].PositionHold = num != 0;

				if (Name == "co") count = num;
				if (Name == "BodyPointMax") for (int i = 0; i < num; i++) Body.Add(0);
				if (Name == "BodyPoint") Body[count] = num;

				if (Name == "GuidePointMax") for (int i = 0; i < num; i++) Guide.Add(0);
				if (Name == "GuidePoint") Guide[count] = num;

			}

			Dr.Close();
			return true;
		}

		//------------------------------------------------------------------------------------------------------------------------
		#region UnDo関連

		private List<Rod0>[] _UndoData = new List<Rod0>[5];
		private int _UndoCount;

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// UnDo用データ領域の作成
		/// </summary>
		public void CreateUnDoMemory()
		{
			for (int i = 0; i < 5; i++)
			{
				_UndoData[i] = new List<Rod0>();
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
		private void CopyRodMemory(List<Rod0> data1, List<Rod0> data2)
		{
			data1.Clear();
			for (int n = 0; n < data2.Count; n++)
			{
				Rod0 dt = new Rod0();
				CopyRodMemorySub(dt, data2[n]);
				data1.Add(dt);
			}
		}

		private void CopyRodMemorySub(Rod0 data1, Rod0 data2)
		{
			Rod0.Copy(data2, data1);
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
		//------------------------------------------------------------------------------------------------------------------------


		#endregion
		// □□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□□
	}

	/// <summary>
	/// Rodのデータクラス
	/// </summary>
	public class Rod0
	{
		public Rod0()
		{
			for (int i = 0; i < 2; i++) Side[i] = new RodSideBase();
		}

		public int sortnum; //並べ替えようの番号

		public int ID;
		public int Dm;
		public RodStrongs Strong = RodStrongs.D;
		public int Count;
		public int Length;
		public int Column;
		public RodSideBase[] Side = new RodSideBase[2];
		public bool Precise = false; //精密ならtrue
		public ParameterDirections ParameterDirection = ParameterDirections.Left;
		public int[] HatarakiArray = new int[8];
		public bool bHatarakiReverse = false;

		public int Hataraki
		{
			get
			{
				int sabun = Math.Abs(Side[c.END].position - Side[c.START].position);
				return sabun;
			}
		}
		public string StrongName
		{
			get
			{
				string[] strStrong = new string[] { "", "D", "DD", "N", "NN" };
				return strStrong[(int)Strong];
			}
		}
		public string RodName
		{
			get
			{
				return String.Format("{0}{1} {2}-{3}", StrongName, Dm, Length, Count);
			}
		}
		public int RodFormNum
		{
			get
			{
				bool bNeji = (Strong == RodStrongs.N || Strong == RodStrongs.NN);
				int[] num = new int[4] { -1, -1, -1, -1 };

				switch (RodForm)
				{
					default: return -1;
					case RodForms.Straight:
						num[0] = 1;
						num[1] = 1;
						num[2] = 902;
						num[3] = 902;
						break;
					case RodForms.SingleAnchor:
						num[0] = 2;
						num[1] = 2;
						num[2] = 913;
						num[3] = 913;
						break;
					case RodForms.SingleHook:
						num[0] = 101;
						num[1] = 101;
						num[2] = 922;
						num[3] = 922;
						break;
					case RodForms.SinglePlate:
						num[0] = 902;
						num[1] = 902;
						num[2] = 902;
						num[3] = 902;
						break;
					case RodForms.SingleTH:
						num[0] = 1001;
						num[1] = 1101;
						num[2] = 1001;
						num[3] = 1101;
						break;
					case RodForms.SingleAnchorHook:
						num[0] = 232;
						num[1] = 232;
						num[2] = 232;
						num[3] = 232;
						break;
					case RodForms.DoubleAnchor:
						num[0] = 3;
						num[1] = 3;
						num[2] = 3;
						num[3] = 3;
						break;
					case RodForms.Anchor_Hook:
						num[0] = 232;
						num[1] = 232;
						num[2] = 232;
						num[3] = 232;
						break;
					case RodForms.Anchor_AnchorHook:
						num[0] = 29;
						num[1] = 29;
						num[2] = 29;
						num[3] = 29;
						break;
					case RodForms.Anchor_Plate:
						num[0] = 913;
						num[1] = 913;
						num[2] = 913;
						num[3] = 913;
						break;
					case RodForms.Anchor_TH:
						num[0] = 1004;
						num[1] = 1104;
						num[2] = 1004;
						num[3] = 1104;
						break;
					case RodForms.DoubleAnchor_At:
						num[0] = 4;
						num[1] = 4;
						num[2] = 4;
						num[3] = 4;
						break;
					case RodForms.Anchor_Hook_At:
						num[0] = 234;
						num[1] = 234;
						num[2] = 234;
						num[3] = 234;
						break;
					case RodForms.Anchor_AnchorHook_At:
						num[0] = 316;
						num[1] = 316;
						num[2] = 316;
						num[3] = 316;
						break;
					case RodForms.DoubleHook:
						num[0] = 8;
						num[1] = 8;
						num[2] = 8;
						num[3] = 8;
						break;
					case RodForms.Hook_AnchorHook:
						num[0] = 221;
						num[1] = 221;
						num[2] = 221;
						num[3] = 221;
						break;
					case RodForms.Hook_Plate:
						num[0] = 922;
						num[1] = 922;
						num[2] = 922;
						num[3] = 922;
						break;
					case RodForms.Hook_TH:
						num[0] = 1003;
						num[1] = 1103;
						num[2] = 1003;
						num[3] = 1103;
						break;
					case RodForms.DoubleHook_At:
						num[0] = 205;
						num[1] = 205;
						num[2] = 205;
						num[3] = 205;
						break;
					case RodForms.Hook_AnchorHook_At:
						num[0] = 371;
						num[1] = 371;
						num[2] = 371;
						num[3] = 371;
						break;
					case RodForms.DoubleAnchorHook:
						num[0] = 25;
						num[1] = 25;
						num[2] = 25;
						num[3] = 25;
						break;
					case RodForms.AnchorHook_Plate:
						num[0] = 232;
						num[1] = 232;
						num[2] = 232;
						num[3] = 232;
						break;
					case RodForms.DoublePlate:
						num[0] = 902;
						num[1] = 902;
						num[2] = 902;
						num[3] = 902;
						break;
					case RodForms.Plate_TH:
						num[0] = 1001;
						num[1] = 1101;
						num[2] = 1001;
						num[3] = 1101;
						break;
					case RodForms.DoubleTH:
						num[0] = 1002;
						num[1] = 1102;
						num[2] = 1002;
						num[3] = 1102;
						break;
				}

				if (Precise)
				{
					if (bNeji) return num[3];
					return num[2];
				}
				else
				{
					if (bNeji) return num[1];
					return num[0];
				}
			}
		}
		public RodForms RodForm;
		public GirderCategorys GirderCategory; //LabelTipのためのカテゴリ：SGirderには存在しない
		public int Level; //LabelTipのためのレベル：SGirderには存在しない		

		/// <summary>
		/// 形状と働きを得る
		/// </summary>
		/// <param name="hataraki"></param>
		/// <returns></returns>
		public RodForms GetRodForms(int[] hataraki)
		{
			for (int i = 0; i < 8; i++) hataraki[i] = 0;

			SideTypes start = Side[c.START].SideType;
			SideTypes end = Side[c.END].SideType;

			if (start == SideTypes.EGPlate) start = SideTypes.Straight; //EGPlateは在来を使うのでStraightとして扱う
			if (end == SideTypes.EGPlate) end = SideTypes.Straight;

			SideTypes pri, sec;
			int[] anclen = new int[2];
			if (start <= end)
			{
				pri = start; sec = end;
				anclen[c.START] = Side[c.START].length;
				anclen[c.END] = Side[c.END].length;

				bHatarakiReverse = false;
			}
			else
			{
				pri = end; sec = start;
				anclen[c.START] = Side[c.END].length;
				anclen[c.END] = Side[c.START].length;

				bHatarakiReverse = true;
			}

			if (pri == SideTypes.Anchor_down || pri == SideTypes.Anchor_up)
			{
				if (pri == sec)
				{
					hataraki[0] = anclen[c.START];
					hataraki[1] = Hataraki;
					hataraki[2] = anclen[c.END];
					return RodForms.DoubleAnchor;
				}
			}

			if (pri == SideTypes.Straight)
			{
				switch (sec)
				{
					case SideTypes.Straight:
						hataraki[0] = Hataraki;
						return RodForms.Straight;
					case SideTypes.Anchor_down:
					case SideTypes.Anchor_up:
						hataraki[0] = anclen[c.END];
						hataraki[1] = Hataraki;
						return RodForms.SingleAnchor;
					case SideTypes.Hook_down:
					case SideTypes.Hook_up:
						hataraki[0] = Hataraki;
						return RodForms.SingleHook;
					case SideTypes.AnchorHook_down:
					case SideTypes.AnchorHook_up:
						hataraki[0] = anclen[c.END];
						hataraki[1] = Hataraki;
						return RodForms.SingleAnchorHook;
					case SideTypes.Plate:
						hataraki[0] = Hataraki;
						return RodForms.SinglePlate;
					case SideTypes.THead:
						hataraki[0] = Hataraki;
						return RodForms.SingleTH;
				}
			}
			if (pri == SideTypes.Anchor_down)
			{
				switch (sec)
				{
					case SideTypes.Hook_down:
						hataraki[0] = Hataraki;
						hataraki[1] = anclen[c.START];
						return RodForms.Anchor_Hook;
					case SideTypes.AnchorHook_down:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						hataraki[2] = anclen[c.END];
						return RodForms.Anchor_AnchorHook;
					case SideTypes.AnchorHook_up:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						hataraki[2] = anclen[c.END];
						return RodForms.Anchor_AnchorHook_At;
					case SideTypes.Plate:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						return RodForms.Anchor_Plate;
					case SideTypes.THead:
						hataraki[0] = Hataraki;
						hataraki[1] = anclen[c.START];
						return RodForms.Anchor_TH;
					case SideTypes.Anchor_up:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						hataraki[2] = anclen[c.END];
						return RodForms.DoubleAnchor_At;
					case SideTypes.Hook_up:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						return RodForms.Anchor_Hook_At;
				}
			}
			if (pri == SideTypes.Anchor_up)
			{
				switch (sec)
				{
					case SideTypes.Hook_up:
						hataraki[0] = Hataraki;
						hataraki[1] = anclen[c.START];
						return RodForms.Anchor_Hook;
					case SideTypes.AnchorHook_up:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						hataraki[2] = anclen[c.END];
						return RodForms.Anchor_AnchorHook;
					case SideTypes.AnchorHook_down:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						hataraki[2] = anclen[c.END];
						return RodForms.Anchor_AnchorHook_At;
					case SideTypes.Plate:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						return RodForms.Anchor_Plate;
					case SideTypes.THead:
						hataraki[0] = Hataraki;
						hataraki[1] = anclen[c.START];
						return RodForms.Anchor_TH;
					case SideTypes.Anchor_down:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						hataraki[2] = anclen[c.END];
						return RodForms.DoubleAnchor_At;
					case SideTypes.Hook_down:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						return RodForms.Anchor_Hook_At;
				}
			}
			if (pri == SideTypes.Hook_down)
			{
				switch (sec)
				{
					case SideTypes.Hook_down:
						hataraki[0] = Hataraki;
						return RodForms.DoubleHook;
					case SideTypes.AnchorHook_down:
						hataraki[0] = Hataraki;
						hataraki[1] = anclen[c.END];
						return RodForms.Hook_AnchorHook;
					case SideTypes.AnchorHook_up:
						hataraki[0] = anclen[c.END];
						hataraki[1] = Hataraki;
						return RodForms.Hook_AnchorHook_At;
					case SideTypes.Plate:
						hataraki[0] = Hataraki;
						return RodForms.Hook_Plate;
					case SideTypes.THead:
						hataraki[0] = Hataraki;
						return RodForms.Hook_TH;
					case SideTypes.Hook_up:
						hataraki[0] = Hataraki;
						return RodForms.DoubleHook_At;
				}
			}
			if (pri == SideTypes.Hook_up)
			{
				switch (sec)
				{
					case SideTypes.Hook_up:
						hataraki[0] = Hataraki;
						return RodForms.DoubleHook;
					case SideTypes.AnchorHook_up:
						hataraki[0] = Hataraki;
						hataraki[1] = anclen[c.END];
						return RodForms.Hook_AnchorHook;
					case SideTypes.AnchorHook_down:
						hataraki[0] = anclen[c.END];
						hataraki[1] = Hataraki;
						return RodForms.Hook_AnchorHook_At;
					case SideTypes.Plate:
						hataraki[0] = Hataraki;
						return RodForms.Hook_Plate;
					case SideTypes.THead:
						hataraki[0] = Hataraki;
						return RodForms.Hook_TH;
					case SideTypes.Hook_down:
						hataraki[0] = Hataraki;
						return RodForms.DoubleHook_At;
				}
			}
			if (pri == SideTypes.AnchorHook_down)
			{
				switch (sec)
				{
					case SideTypes.AnchorHook_down:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						hataraki[2] = anclen[c.END];
						return RodForms.DoubleAnchorHook;
					case SideTypes.Plate:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						return RodForms.AnchorHook_Plate;
				}
			}
			if (pri == SideTypes.AnchorHook_up)
			{
				switch (sec)
				{
					case SideTypes.AnchorHook_up:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						hataraki[2] = anclen[c.END];
						return RodForms.DoubleAnchorHook;
					case SideTypes.Plate:
						hataraki[0] = anclen[c.START];
						hataraki[1] = Hataraki;
						return RodForms.AnchorHook_Plate;
				}
			}
			if (pri == SideTypes.Plate)
			{
				switch (sec)
				{
					case SideTypes.Plate:
						hataraki[0] = Hataraki;
						return RodForms.DoublePlate;
					case SideTypes.THead:
						hataraki[0] = Hataraki;
						return RodForms.Plate_TH;
				}
			}
			if (pri == SideTypes.THead)
			{
				switch (sec)
				{
					case SideTypes.THead:
						hataraki[0] = Hataraki;
						return RodForms.DoubleTH;
				}
			}



			return RodForms.Empty;
		}

		/// <summary>
		/// コピーメソッド
		/// </summary>
		/// <param name="src"></param>
		/// <param name="des"></param>
		static public void Copy(Rod0 src, Rod0 des)
		{
			des.ID = src.ID;
			des.Dm = src.Dm;
			des.Strong = src.Strong;
			des.Count = src.Count;
			des.Length = src.Length;
			des.Column = src.Column;
			des.Precise = src.Precise;
			des.ParameterDirection = src.ParameterDirection;
			des.RodForm = src.RodForm;
			des.HatarakiArray = (int[])src.HatarakiArray.Clone();

			for (int div = c.START; div <= c.END; div++) RodSideBase.Copy(src.Side[div], des.Side[div]);
		}

		public bool IsSideView(int side)
		{
			if (IsOnSideHataraki(side))
			{
				if (IsNonFree()) return true;

				if (Side[side].LinkID > 0) return false;

				switch (Side[side].SideType)
				{
					case SideTypes.Anchor_down:
					case SideTypes.Anchor_up:
					case SideTypes.AnchorHook_down:
					case SideTypes.AnchorHook_up:
						if (ParameterDirection == ParameterDirections.Left && side == c.START) return true;
						if (ParameterDirection == ParameterDirections.Right && side == c.END) return true;
						break;
				}
			}
			return false;
		}

		public bool IsHatarakiView()
		{
			if (IsOnHataraki())
			{
				if (IsNonFree()) return true;

				if (RodForm == RodForms.DoubleAnchor_At)
				{
					if ((Side[c.START].SideType == SideTypes.Anchor_down || Side[c.START].SideType == SideTypes.Anchor_up) &&
						(Side[c.END].SideType == SideTypes.Anchor_down || Side[c.END].SideType == SideTypes.Anchor_up)) return true;
				}

				switch (RodForm)
				{
					case RodForms.DoubleAnchor:
						return true;
				}

				if (ParameterDirection == ParameterDirections.Right)
				{
					if (Side[c.END].LinkID > 0) return true;
					switch (Side[c.END].SideType)
					{
						case SideTypes.Straight:
						case SideTypes.Hook_down:
						case SideTypes.Hook_up:
						case SideTypes.Plate:
						case SideTypes.THead:
							return true;
					}
				}
				else
				{
					if (Side[c.START].LinkID > 0) return true;
					switch (Side[c.START].SideType)
					{
						case SideTypes.Straight:
						case SideTypes.Hook_down:
						case SideTypes.Hook_up:
						case SideTypes.Plate:
						case SideTypes.THead:
							return true;
					}
				}
			}
			return false;
		}

		public bool IsNonFree()
		{
			switch (RodForm)
			{
				case RodForms.SingleTH:
				case RodForms.Anchor_TH:
				case RodForms.Anchor_Hook:
				case RodForms.Anchor_Hook_At:
				case RodForms.Anchor_AnchorHook:
				case RodForms.Anchor_AnchorHook_At:
				case RodForms.AnchorHook_Plate:
				case RodForms.DoubleAnchorHook:
				case RodForms.DoubleHook:
				case RodForms.DoubleHook_At:
				case RodForms.DoublePlate:
				case RodForms.DoubleTH:
				case RodForms.Hook_AnchorHook:
				case RodForms.Hook_AnchorHook_At:
				case RodForms.Hook_Plate:
				case RodForms.Hook_TH:
				case RodForms.Plate_TH:
				case RodForms.SingleAnchorHook:
				case RodForms.SingleHook:
					return true;
			}
			return false;
		}

		public void SetParameterDirection_onHataraki()
		{
			if (RodForm == RodForms.DoubleAnchor_At)
			{
				if ((Side[c.START].SideType == SideTypes.Anchor_down || Side[c.START].SideType == SideTypes.Anchor_up) &&
					(Side[c.END].SideType == SideTypes.Anchor_down || Side[c.END].SideType == SideTypes.Anchor_up)) return;
			}


			switch (RodForm)
			{
				case RodForms.DoubleAnchor:
				case RodForms.Anchor_Hook:
				case RodForms.Anchor_Hook_At:
				case RodForms.DoubleAnchorHook:
					return;
			}


			switch (Side[c.START].SideType)
			{
				case SideTypes.Anchor_down:
				case SideTypes.Anchor_up:
				case SideTypes.AnchorHook_down:
				case SideTypes.AnchorHook_up:
					ParameterDirection = ParameterDirections.Right;
					return;
			}
			switch (Side[c.END].SideType)
			{
				case SideTypes.Anchor_down:
				case SideTypes.Anchor_up:
				case SideTypes.AnchorHook_down:
				case SideTypes.AnchorHook_up:
					ParameterDirection = ParameterDirections.Left;
					return;
			}
		}

		public bool IsOnHataraki()
		{
			switch (RodForm)
			{
				case RodForms.Straight:
				case RodForms.SinglePlate:
					return false;
			}
			return true;
		}

		public bool IsOnSideHataraki(int side)
		{
			switch (Side[side].SideType)
			{
				case SideTypes.Straight:
				case SideTypes.THead:
				case SideTypes.Plate:
				case SideTypes.Hook_down:
				case SideTypes.Hook_up:
					return false;
			}
			return true;
		}
	}

	/// <summary>
	/// 端部のデータクラス
	/// </summary>
	public class RodSideBase
	{
		public int LinkID;
		public JointTypes JointType;
		public SideTypes SideType;
		public int length;
		public bool PositionHold = false;
		public bool CutSide = false; //切断が入る端部か否か
		private int _position;


		public int position
		{
			get
			{
				return _position;
			}
			set
			{
				if (PositionHold == false) _position = value;
			}
		}

		/// <summary>
		/// コピーメソッド
		/// </summary>
		/// <param name="src"></param>
		/// <param name="des"></param>
		static public void Copy(RodSideBase src, RodSideBase des)
		{
			des.LinkID = src.LinkID;
			des.JointType = src.JointType;
			des.SideType = src.SideType;
			des.length = src.length;
			des._position = src._position;
			des.PositionHold = src.PositionHold;
			des.CutSide = src.CutSide;
		}
	}

	/// <summary>
	/// スターラップ形状
	/// </summary>
	public enum StirrupForms { Empty = -1, Z = 0, H = 1, Yousetsu = 2, U180 = 3, U135 = 4, U110 = 5, U90 = 6, F = 7, T = 8, E = 9, BE = 10, AH = 11, U180RV = 12, DoubleAnchor = 13 }
	/// <summary>
	/// スターラップのカテゴリー
	/// </summary>
	public enum StirrupFormTypes { Stirrup = 0, Captai = 1, Nakago = 2, Habadome = 3, Fukashi = 4 }
	/// <summary>
	/// スターラップの鉄筋種別
	/// </summary>
	public enum StirrupStrongs { D = 1, DD = 2, S = 3, SS = 4 }


	/// <summary>
	/// スターラップの大きなデータクラス
	/// </summary>
	public class Stirrup0
	{
		/// <summary>
		/// スパン（梁の領域）のデータクラス
		/// </summary>
		public class Span
		{
			/// <summary>
			/// 開始位置
			/// </summary>
			public int StartPosition;
			/// <summary>
			/// 終了位置
			/// </summary>
			public int EndPosition;
			/// <summary>
			/// 領域の長さ
			/// </summary>
			public int Length
			{
				get
				{
					return Math.Abs(EndPosition - StartPosition);
				}
			}

			/// <summary>
			/// インデックス
			/// </summary>
			public int index;

			/// <summary>
			/// 梁の中の領域（端部、中央など）のデータクラス
			/// </summary>
			public class Range
			{
				/// <summary>
				/// 始端位置・終端位置
				/// </summary>
				public int StartPosition, EndPosition;
				/// <summary>
				/// レンジの幅
				/// </summary>
				public int Length
				{
					get
					{
						return Math.Abs(EndPosition - StartPosition);
					}
				}
				/// <summary>
				/// 表示時の縦の順番
				/// </summary>
				public int VerticalPosition;
				/// <summary>
				/// スターラップのコレクション
				/// </summary>
				public List<StirrupRod> RodCollection = new List<StirrupRod>();

				/// <summary>
				/// このレンジがスターラップかフカシか
				/// </summary>
				public StirrupFormTypes RangeFormType
				{
					get
					{
						if (RodCollection.Exists(r => r.FormType == StirrupFormTypes.Fukashi)) return StirrupFormTypes.Fukashi;
						else return StirrupFormTypes.Stirrup;
					}
				}
			}
			/// <summary>
			/// Rangeのコレクション
			/// </summary>
			public List<Range> RangeCollection = new List<Range>();
		}
		/// <summary>
		/// 梁の中のスターラップコレクション
		/// </summary>
		public List<Span> SpanCollection = new List<Span>();

		/// <summary>
		/// データ書き出し
		/// </summary>
		public bool DataWrite(string Filename)
		{
			DataWrite Dw = new DataWrite();
			if (Dw.Open(Filename) == false) return false;

			Dw.dString(":::SGirder Stirrup Format Ver1.00:::");
			Dw.dEnter();
			Dw.dWrite("SpanMax", SpanCollection.Count, 5);
			Dw.dEnter();
			for (int span = 0; span < SpanCollection.Count; span++)
			{
				Dw.dWrite("SpanIndex", span, 5);
				Dw.dWrite("Span_StartPosition", SpanCollection[span].StartPosition, 5);
				Dw.dWrite("Span_EndPosition", SpanCollection[span].EndPosition, 5);
				Dw.dWrite("Span_SpanIndex", SpanCollection[span].index, 5);
				Dw.dEnter();

				Dw.dWrite("RangeMax", SpanCollection[span].RangeCollection.Count, 5);
				Dw.dEnter();

				for (int range = 0; range < SpanCollection[span].RangeCollection.Count; range++)
				{
					Dw.dWrite("RangeIndex", range, 5);
					Dw.dWrite("Range_StartPosition", SpanCollection[span].RangeCollection[range].StartPosition, 5);
					Dw.dWrite("Range_EndPosition", SpanCollection[span].RangeCollection[range].EndPosition, 5);
					Dw.dWrite("Range_VerticalPosition", SpanCollection[span].RangeCollection[range].VerticalPosition, 5);
					Dw.dEnter();

					Dw.dWrite("RodMax", SpanCollection[span].RangeCollection[range].RodCollection.Count, 5);
					Dw.dEnter();
					for (int rod = 0; rod < SpanCollection[span].RangeCollection[range].RodCollection.Count; rod++)
					{
						Dw.dWrite("RodIndex", rod, 5);
						Dw.dWrite("Rod_FormType", (int)SpanCollection[span].RangeCollection[range].RodCollection[rod].FormType, 5);
						Dw.dWrite("Rod_Form", (int)SpanCollection[span].RangeCollection[range].RodCollection[rod].Form, 5);
						Dw.dWrite("Rod_Dm", SpanCollection[span].RangeCollection[range].RodCollection[rod].Dm, 5);
						Dw.dWrite("Rod_Strong", (int)SpanCollection[span].RangeCollection[range].RodCollection[rod].Strong, 5);
						Dw.dWrite("Rod_Pitch", SpanCollection[span].RangeCollection[range].RodCollection[rod].Pitch, 5);
						Dw.dWrite("Rod_Count", SpanCollection[span].RangeCollection[range].RodCollection[rod].Count, 5);
						Dw.dWrite("Rod_MultiNum", SpanCollection[span].RangeCollection[range].RodCollection[rod].MultiNum, 5);
						Dw.dWrite("Rod_Length", SpanCollection[span].RangeCollection[range].RodCollection[rod].Length, 5);
						Dw.dEnter();
						for (int i = 0; i < 8; i++)
						{
							Dw.dWrite("Rod_HatarakiIndex", i, 5);
							Dw.dWrite("Rod_HatarakiArray", SpanCollection[span].RangeCollection[range].RodCollection[rod].HatarakiArray[i], 5);
							Dw.dEnter();
						}
						Dw.dWrite("Rod_RodFormNum", SpanCollection[span].RangeCollection[range].RodCollection[rod].RodFormNum, 5);
						Dw.dWrite("Rod_HatarakiHorizon", SpanCollection[span].RangeCollection[range].RodCollection[rod].Hataraki.Horizon, 5);
						Dw.dWrite("Rod_VerticalHorizon", SpanCollection[span].RangeCollection[range].RodCollection[rod].Hataraki.Vertical, 5);
						Dw.dEnter();
						Dw.dWrite("Rod_FukashiRotation", (int)SpanCollection[span].RangeCollection[range].RodCollection[rod].Fukashi.FukashiRotation, 5);
						for (int i = 0; i < 8; i++)
						{
							Dw.dWrite("Rod_HatarakiIndex", i, 5);
							Dw.dWrite("Rod_FukashiHataraki", SpanCollection[span].RangeCollection[range].RodCollection[rod].Fukashi.Hataraki[i], 5);
							Dw.dEnter();
						}


					}
				}
			}

			Dw.Close();
			return true;
		}


	}

	/// <summary>
	/// フカシのタイプ
	/// </summary>
	public enum FukashiRotations
	{
		/// <summary>上部</summary>
		Top = 0,
		/// <summary>
		/// 底部
		/// </summary>
		Bottom = 1,
		/// <summary>
		/// 左
		/// </summary>
		Left = 2,
		/// <summary>
		/// 右
		/// </summary>
		Right = 3
	}

	/// <summary>
	/// スターラップデータクラス
	/// </summary>
	public class StirrupRod
	{
		/// <summary>
		/// 径
		/// </summary>
		public int Dm;
		/// <summary>
		/// 鉄筋種別
		/// </summary>
		public StirrupStrongs Strong;

		/// <summary>
		/// 形状
		/// </summary>
		public StirrupForms Form;
		/// <summary>
		/// カテゴリー
		/// </summary>
		public StirrupFormTypes FormType;
		/// <summary>
		/// ＠ピッチ
		/// </summary>
		public int Pitch;
		/// <summary>
		/// 本数(@pitch)
		/// </summary>
		public int Count;
		/// <summary>
		/// 本数(段数、列数)
		/// </summary>
		public int MultiNum;
		/// <summary>
		/// 切り寸
		/// </summary>
		public int Length;
		/// <summary>
		/// 働き（長さ計算用）
		/// </summary>
		public int[] HatarakiArray = new int[8];
		/// <summary>
		/// 形状番号
		/// </summary>
		public int RodFormNum;
		/// <summary>
		/// 働き(横ｘ縦)のデータクラス
		/// </summary>
		public class Square
		{
			/// <summary>
			/// 横
			/// </summary>
			public int Horizon;
			/// <summary>
			/// 縦
			/// </summary>
			public int Vertical;
		}
		/// <summary>
		/// 働き(横ｘ縦)
		/// </summary>
		public Square Hataraki = new Square();

		/// <summary>
		/// フカシのデータクラス
		/// </summary>
		public class FukashiBase
		{
			/// <summary>
			/// フカシタイプ
			/// </summary>
			public FukashiRotations FukashiRotation = FukashiRotations.Top;
			/// <summary>
			/// 働き
			/// </summary>
			public int[] Hataraki = new int[8];
		}
		/// <summary>
		/// フカシ
		/// </summary>
		public FukashiBase Fukashi = new FukashiBase();

		/// <summary>
		/// 表示用文字列
		/// </summary>
		public string strName
		{
			get
			{
				string str = "";
				switch (Form)
				{
					case StirrupForms.Z:
					case StirrupForms.H:
					case StirrupForms.Yousetsu:
					case StirrupForms.U180:
					case StirrupForms.U180RV:
					case StirrupForms.U135:
					case StirrupForms.U110:
					case StirrupForms.U90:
						str = String.Format("{4}{5} ({0})({1})={2}-{3}",
							Hataraki.Horizon, Hataraki.Vertical, Length, _strCount, Strong.ToString(), Dm);
						break;

					case StirrupForms.DoubleAnchor:
						str = String.Format("{0}{1} ({2})({3})({4})={5}-{6}",
							Strong.ToString(), Dm, Fukashi.Hataraki[0], Fukashi.Hataraki[1], Fukashi.Hataraki[2], Length, _strCount);
						break;


					default:
						int ht = 0;
						switch (FormType)
						{
							case StirrupFormTypes.Stirrup:
							case StirrupFormTypes.Nakago:
								ht = Hataraki.Vertical;
								break;
							case StirrupFormTypes.Captai:
							case StirrupFormTypes.Habadome:
								ht = Hataraki.Horizon;
								break;
						}
						str = String.Format("{3}{4} {0}({1})-{2}", Length, ht, _strCount, Strong.ToString(), Dm);
						break;
				}

				return str;
			}
		}

		/// <summary>
		/// 表示用文字列（本数）
		/// </summary>
		private string _strCount
		{
			get
			{
				if (MultiNum == 1) return Count.ToString();
				else return String.Format("{0}x{1}={2}", Count, MultiNum, Count * MultiNum);
			}
		}

		/// <summary>
		/// 切寸をセットするメソッド
		/// </summary>
		public void SetRodLength()
		{
			int rfm = GetRodForms(HatarakiArray);

			RodFormNum = Math.Abs(rfm);
		}


		/// <summary>
		/// 形状と働きを得る
		/// </summary>
		/// <param name="hataraki"></param>
		/// <returns></returns>
		private int GetRodForms(int[] hataraki)
		{
			for (int i = 0; i < 8; i++) hataraki[i] = 0;

			//	public enum StirrupForms { Empty = -1, Z = 0, H = 1, Yousetsu = 2, U180 = 3, U135 = 4, U110 = 5, U90 = 6,
			//   F = 7, T = 8, E = 9, BE = 10, AH = 11 }
			int ht;
			switch (FormType)
			{
				default:
				case StirrupFormTypes.Stirrup:
				case StirrupFormTypes.Nakago:
					ht = Hataraki.Vertical;
					break;
				case StirrupFormTypes.Captai:
				case StirrupFormTypes.Habadome:
					ht = Hataraki.Horizon;
					break;
			}

			switch (Form)
			{
				case StirrupForms.Z:
					hataraki[0] = Hataraki.Horizon;
					hataraki[1] = Hataraki.Vertical;
					return 21;
				case StirrupForms.H:
					hataraki[0] = Hataraki.Horizon;
					hataraki[1] = Hataraki.Vertical;
					return 23;
				case StirrupForms.U180:
				case StirrupForms.U180RV:
					hataraki[0] = Hataraki.Vertical;
					hataraki[1] = Hataraki.Horizon;
					hataraki[2] = Hataraki.Vertical;
					return 25;
				case StirrupForms.U135:
					hataraki[0] = Hataraki.Vertical;
					hataraki[1] = Hataraki.Horizon;
					hataraki[2] = Hataraki.Vertical;
					hataraki[3] = 135;
					return 26;
				case StirrupForms.U110:
					hataraki[0] = Hataraki.Vertical;
					hataraki[1] = Hataraki.Horizon;
					hataraki[2] = Hataraki.Vertical;
					hataraki[3] = 110;
					return 25;
				case StirrupForms.U90:
					hataraki[0] = Hataraki.Vertical;
					hataraki[1] = Hataraki.Horizon;
					hataraki[2] = Hataraki.Vertical;
					return 27;
				case StirrupForms.Yousetsu:
					hataraki[0] = Hataraki.Horizon;
					hataraki[1] = Hataraki.Vertical;
					return 480;
				case StirrupForms.T:
					hataraki[0] = ht;
					return 8;
				case StirrupForms.F:
					hataraki[0] = ht;
					return 9;
				case StirrupForms.E:
					hataraki[0] = ht;
					return 230;
				case StirrupForms.BE:
					hataraki[1] = ht;
					return -3;
				case StirrupForms.AH:
					hataraki[0] = ht;
					return 231;

				case StirrupForms.DoubleAnchor:
					hataraki[0] = Fukashi.Hataraki[0];
					hataraki[1] = Fukashi.Hataraki[1];
					hataraki[2] = Fukashi.Hataraki[2];
					return 3;
			}

			return -1;
		}


	}


	/// <summary>
	/// 軸ガイド
	/// </summary>
	public class AxisGuide
	{
		/// <summary>
		/// 座標
		/// </summary>
		public int point;
		/// <summary>
		/// 名前
		/// </summary>
		public string Name = "";

	}

	/// <summary>
	/// ラベルガイド(符号など)
	/// </summary>
	public class LabelGuide
	{
		/// <summary>
		/// 座標
		/// </summary>
		public int point;
		/// <summary>
		/// 名前
		/// </summary>
		public string Name = "";

	}

	/// <summary>
	/// ラベルガイド(上端・下端等)
	/// </summary>
	public class LabelTip : LabelGuide
	{
		/// <summary>
		/// 行
		/// </summary>
		public int Column;
	}


	////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
	/// <summary>
	/// 梁の計算結果を梁エディターにコンバートするクラス
	/// </summary>
	public class WriteWithSGerder
	{
		private int _iBlockIndex;
		private GirSpec _CGirSpec;
		private GirBlock _CBlock;
		private GirBody _CSpan;
		private List<AxisGuide> _AxisListX, _AxisListY;
		//private Axis.DataArray _CAxis;
		private string _strDataFolder;
		private string _strProductCode;
		private string _strFlorName;
		private string _strSaveFolder;

		private string _strNewDataPath, _strNewStirrupPath;

		private RodKindConvTable _CRodKindConvTable;

		private class IdList
		{
			public int OldNum;
			public int NewID;
		}

		private List<SekisanToDinCAD.BodyPoints> _BodyPointList = null;

		/// <summary>
		/// コンストラクタ
		/// </summary>
		/// <param name="BlockIndex"></param>
		/// <param name="CBlock"></param>
		/// <param name="CSpan"></param>
		public WriteWithSGerder(int BlockIndex, List<AxisGuide> ListX, List<AxisGuide> ListY, GirBlock CBlock, GirBody CSpan, GirSpec CGirSpec,
			string strDataFolder, string strProductCode, string strFlorName, string strSaveFolder,RodKindConvTable CRodKindConvTable)
		{
			_AxisListX = ListX;
			_AxisListY = ListY;
			_iBlockIndex = BlockIndex;
			_CGirSpec = CGirSpec;
			_CBlock = CBlock;
			_CSpan = CSpan;
			_strDataFolder = strDataFolder;
			_strProductCode = strProductCode;
			_strFlorName = strFlorName;
			_strSaveFolder = strSaveFolder;
			_CRodKindConvTable = CRodKindConvTable;
		}

		/// <summary>
		/// 変換の実行
		/// </summary>
		public void DoExec()
		{
			var pack = new SekisanToDinCAD.BodyPointPackage();
			_BodyPointList = pack.DataRead($"{_strDataFolder}\\GirRod\\{_strFlorName}\\BL{_CBlock[_iBlockIndex].Num:D5}_position.xml");

			GirRod Uwa = ReadRod(1);
			GirRod Shita = ReadRod(2);
			GirRod Hara = ReadRod(3);
			GirRod Hojo = ReadRod(4);
			GirStirrup ATSStirrup = ReadStirrup();

			List<AxisGuide> AxisGuides = new List<AxisGuide>();
			List<LabelGuide> LabelGuides = new List<LabelGuide>();
			List<LabelTip> LabelTips = new List<LabelTip>();

			#region SGirder

			GirderRod0 Girder = new GirderRod0();

			int IdOffset=0;
			List<IdList> UwaIds = GetIdList(Uwa, ref IdOffset);
			List<IdList> ShitaIds = GetIdList(Shita, ref IdOffset);
			List<IdList> HaraIds = GetIdList(Hara, ref IdOffset);
			List<IdList> HojoIds = GetIdList(Hojo, ref IdOffset);
			
			int ColumnOffset = 0;
			ColumnOffset = ConvertRod(Uwa, Girder, ColumnOffset, UwaIds, GirderCategorys.Uwa);
			ColumnOffset += 2;
			ColumnOffset = ConvertRod(Hara, Girder, ColumnOffset, HaraIds, GirderCategorys.Hara);
			ColumnOffset += 2;
			ColumnOffset = ConvertRod(Shita, Girder, ColumnOffset, ShitaIds, GirderCategorys.Shita);
			ColumnOffset += 2;
			ColumnOffset = ConvertRod(Hojo, Girder, ColumnOffset, HojoIds, GirderCategorys.Hojo);
			ColumnOffset += 2;

			Girder.LocationType = LocationTypes.Relative;

			var strFilename = System.IO.Path.GetFileName(_strNewDataPath);
			Girder.strAxisLineName = System.IO.Path.GetFileNameWithoutExtension(strFilename);

			#endregion

			List<int> Body = ConvertBody();
			List<int> Guide = new List<int>();

			Stirrup0 SGirStirrup = new Stirrup0();

			ConvertStirrup(ATSStirrup, SGirStirrup, Body);

			ConvertAxis(AxisGuides, LabelGuides);

			ConvertLabelTip(Girder, LabelTips);

			///データの書き出し
			WriteGirderData(Body, Guide, Girder, SGirStirrup, AxisGuides, LabelGuides, LabelTips);

		}

		/// <summary>
		/// ロッドファイルの取り込み
		/// </summary>
		/// <param name="cat"></param>
		/// <returns></returns>
		private GirRod ReadRod(int cat)
		{
			string Filename = String.Format("{0}\\GirRod\\{1}\\BL{2:D5}CAT{3:D2}.grd",
					_strDataFolder, _strFlorName, _CBlock[_iBlockIndex].Num,cat);

			_strNewDataPath = String.Format("{0}\\FL{1}_{2}.grd", _strSaveFolder, _strFlorName, GetFilename());

			GirRod CRod = new GirRod(_CGirSpec);

			CRod.LoadRodData(Filename);

			for (int lv = 0; lv < CRod.info.EixstLevelCount; lv++)
			{
				CRod.info.v_index_num[lv] = CRod.GetRodVIndexMaxAtLevel(lv);
			}

			return CRod;
		}

		private GirStirrup ReadStirrup()
		{
			string Filename = String.Format("{0}\\GirRod\\{1}\\BL{2:D5}.stp",
					_strDataFolder, _strFlorName, _CBlock[_iBlockIndex].Num);

			_strNewStirrupPath = String.Format("{0}\\FL{1}_{2}.gstr", _strSaveFolder, _strFlorName, GetFilename());

			GirStirrup CStirrup = new GirStirrup();
			CStirrup.LoadStirrup(Filename);

			return CStirrup;
		}

		private string GetFilename()
		{
				int[] span = new int[2];

				span[c.START] = _CSpan.GetGirBodyIndex(_CBlock[_iBlockIndex].GirBodyList[0]);
				span[c.END] = _CSpan.GetGirBodyIndex(_CBlock[_iBlockIndex].GirBodyList[_CBlock[_iBlockIndex].GirBodyMax - 1]);
				if (span[c.START] != -1 && span[c.END] != -1)
				{
					string main_ax = _CSpan[span[c.START]].AxisName;
					string start_ax = _CSpan[span[c.START]].Side[c.START].AxisName;
					string end_ax = _CSpan[span[c.END]].Side[c.END].AxisName;

					string filename = String.Format("{0}通り{1}-{2}間", main_ax, start_ax, end_ax);

					return filename;
				}

				return "_____";
		}

		private List<IdList> GetIdList(GirRod CRod,ref int IdOffset)
		{
			List<IdList> IDs = new List<IdList>();
			foreach (GirRod.DataArray rod in CRod.Data)
			{
				IdList data = new IdList();
				data.OldNum= rod.Num;
				data.NewID = ++IdOffset;
				IDs.Add(data);
			}

			return IDs;
		}

		private int ConvertRod(GirRod CRod, GirderRod0 Girder, int ColumnOffset, List<IdList> IDs, GirderCategorys GirderCategory)
		{
			//起点を得る
			int span = _CSpan.GetGirBodyIndex(_CBlock[_iBlockIndex].GirBodyList[0]);
			if (span == -1) return ColumnOffset;
			int dmt = -_CSpan[span].Side[c.START].p1; //起点

			if (_BodyPointList != null)
			{
				var min = _BodyPointList.FindAll(b => b.BodyType == SekisanToDinCAD.BodyTypes.Body).Min(d => d.position);
				dmt = -min;
			}

			//鉄筋の変換
			foreach (GirRod.DataArray rod in CRod.Data)
			{
				int col = 0;
				for (int lv = 0; lv <= rod.Level; lv++)
				{
					col += CRod.info.v_index_num[lv] + 1;
				}
				int column = ColumnOffset + col - rod.v_Index;

				Rod0 newRod = new Rod0();
				IdList idItem = IDs.Find(delegate (IdList data)
				{
					return data.OldNum == rod.Num;
				});
				#region 例外処理
				if (idItem == null)
				{
					throw new ApplicationException("List<IdList>の入れ替えテーブルでトラブルが発生しています。");
				}
				#endregion
				newRod.ID = idItem.NewID;
				newRod.Dm = rod.Dm;
				newRod.Strong = _CRodKindConvTable.MainRodKind[rod.Strong];
				newRod.Length = rod.Length;
				newRod.Count = 1;
				newRod.Column = column;
				for (int side = c.START; side <= c.END; side++)
				{
					IdList SideItem = IDs.Find(delegate (IdList data)
					{
						return data.OldNum == rod.Link[side];
					});
					if (SideItem == null)
					{
						newRod.Side[side].LinkID = 0;
					}
					else
					{
						newRod.Side[side].LinkID = SideItem.NewID;
					}
					switch (rod.JointType[side])
					{
						case c.KASANE: newRod.Side[side].JointType = JointTypes.Lap; break;
						case c.ASSETSU: newRod.Side[side].JointType = JointTypes.Assetsu; break;
						case c.YOUSETSU: newRod.Side[side].JointType = JointTypes.Yousetsu; break;
						case c.TOKUSHU: newRod.Side[side].JointType = JointTypes.EGJoint; break;
						case c.MACHINE:
							switch (rod.CouplerType[side])
							{
								case CouplerType.Ace: newRod.Side[side].JointType = JointTypes.Ace; break;
								case CouplerType.Epoch: newRod.Side[side].JointType = JointTypes.Epoch; break;
								case CouplerType.Boltops: newRod.Side[side].JointType = JointTypes.Boltops; break;
								case CouplerType.TopsJoint: newRod.Side[side].JointType = JointTypes.TopsJoint; break;
							}
							break;
					}
					switch (rod.AncType[side])
					{
						case AncTypes.Straight: newRod.Side[side].SideType = SideTypes.Straight; break;
						case AncTypes.DownAnchor: newRod.Side[side].SideType = SideTypes.Anchor_down; break;
						case AncTypes.UpAnchor: newRod.Side[side].SideType = SideTypes.Anchor_up; break;
						case AncTypes.Plate: newRod.Side[side].SideType = SideTypes.Plate; break;
						case AncTypes.THead: newRod.Side[side].SideType = SideTypes.THead; break;
						case AncTypes.DownHook: newRod.Side[side].SideType = SideTypes.Hook_down; break;
						case AncTypes.UpHook: newRod.Side[side].SideType = SideTypes.Hook_up; break;
						case AncTypes.DownAncHook: newRod.Side[side].SideType = SideTypes.AnchorHook_down; break;
						case AncTypes.UpAncHook: newRod.Side[side].SideType = SideTypes.AnchorHook_up; break;
					}
					newRod.Side[side].length = rod.AncLen[side];
					newRod.Side[side].PositionHold = false;
					newRod.Side[side].position = dmt + rod.Pos[side];
				}

				if (newRod.Side[c.START].LinkID > 0)
				{
					if (newRod.Side[c.END].SideType != SideTypes.Straight) newRod.Side[c.START].CutSide = true;
				}
				#region 働き優先

				bool[] Anc = new bool[2] { false, false };
				for (int div = c.START; div <= c.END; div++)
				{
					switch (newRod.Side[div].SideType)
					{
						case SideTypes.Anchor_down:
						case SideTypes.Anchor_up:
						case SideTypes.AnchorHook_down:
						case SideTypes.AnchorHook_up:
							Anc[div] = true;
							break;
					}
				}

				if (Anc[c.START] && Anc[c.END])
				{
					newRod.ParameterDirection = ParameterDirections.Left;
				}
				else if (Anc[c.END])
				{
					if (rod.DispWidth)
					{//働き優先
						newRod.ParameterDirection = ParameterDirections.Left;
					}
					else
					{//アンカー優先
						newRod.ParameterDirection = ParameterDirections.Right;
					}
				}
				else if (Anc[c.START])
				{
					if (rod.DispWidth)
					{//働き優先
						newRod.ParameterDirection = ParameterDirections.Right;
					}
					else
					{//アンカー優先
						newRod.ParameterDirection = ParameterDirections.Left;
					}
				}


				#endregion


				newRod.RodForm = newRod.GetRodForms(newRod.HatarakiArray);
				newRod.GirderCategory = GirderCategory;
				newRod.Level = rod.Level;

				Girder.Data.Add(newRod);
			}

			//オフセットを返す
			int ResultOffset = ColumnOffset;
			for (int lv = 0; lv < CRod.info.EixstLevelCount; lv++)
			{
				ResultOffset += CRod.info.v_index_num[lv];
			}
			return ResultOffset;
		}

		private List<int> ConvertBody()
		{
			if (_BodyPointList != null)
			{
				var Datas = _BodyPointList.FindAll(d => d.BodyType == SekisanToDinCAD.BodyTypes.Body);


				var int_list = Datas.Select(d => d.position).ToList();
				var num = int_list[0];
				for (int i = 0; i < int_list.Count; i++) int_list[i] -= num;

				return int_list;
			}
			else
			{
				List<int> BodyPoint = new List<int>();

				int span = _CSpan.GetGirBodyIndex(_CBlock[_iBlockIndex].GirBodyList[0]);
				if (span == -1) return BodyPoint;
				int dmt = -_CSpan[span].Side[c.START].p1; //起点

				for (int sp = 0; sp < _CBlock[_iBlockIndex].GirBodyMax; sp++)
				{
					span = _CSpan.GetGirBodyIndex(_CBlock[_iBlockIndex].GirBodyList[sp]);
					if (span == -1) continue;

					if (sp == 0)
					{
						BodyPoint.Add(dmt + _CSpan[span].Side[c.START].p1);
						if (_CSpan[span].Side[c.START].p1 != _CSpan[span].Side[c.START].p2)
						{
							BodyPoint.Add(dmt + _CSpan[span].Side[c.START].p2);
						}
					}
					BodyPoint.Add(dmt + _CSpan[span].Side[c.END].p1);
					if (_CSpan[span].Side[c.END].p1 != _CSpan[span].Side[c.END].p2)
					{
						BodyPoint.Add(dmt + _CSpan[span].Side[c.END].p2);
					}
				}

				return BodyPoint;
			}
		}

		private void ConvertStirrup(GirStirrup ATSStirrup, Stirrup0 SGirStirrup, List<int> Body)
		{
			//起点を得る
			int span_index = _CSpan.GetGirBodyIndex(_CBlock[_iBlockIndex].GirBodyList[0]);
			if (span_index == -1) return ;
			int dmt = -_CSpan[span_index].Side[c.START].p1; //起点

			if (_BodyPointList != null)
			{
				var min = _BodyPointList.FindAll(b => b.BodyType == SekisanToDinCAD.BodyTypes.Body).Min(d => d.position);
				dmt = -min;
			}


			foreach (var ats in ATSStirrup.Data)
			{
				var span = _CSpan.Data.Find(s => s.num == ats.SpanNum); //躯体
				if (span != null)
				{
					int x1 = dmt + span.Side[c.START].p2;

					int SpanIndex = Body.IndexOf(x1);
					if (SpanIndex != -1)
					{
						if (Body.Count <= SpanIndex + 1)
						{
							ATSMessageBox.ShowErrer("ConvertStirrup()でBody.Countの値が不正です。");
							continue;
						}
						int x2 = Body[SpanIndex + 1];

						var SpanRange = SGirStirrup.SpanCollection.Find(s => s.StartPosition == x1 && s.EndPosition == x2);

						if (SpanRange == null)
						{
							SpanRange = new Stirrup0.Span();
							SpanRange.StartPosition = x1;
							SpanRange.EndPosition = x2;
							SpanRange.index = SpanIndex; ;
							SGirStirrup.SpanCollection.Add(SpanRange);
						}

						int Start= dmt + ats.position[c.START];
						int End= dmt + ats.position[c.END];

						var Range = SpanRange.RangeCollection.Find(r => r.StartPosition == Start &&
																		r.EndPosition == End &&
																		r.RodCollection.Count < 4);
						if (Range == null)
						{
							Range = new Stirrup0.Span.Range();
							Range.StartPosition = Start;
							Range.EndPosition = End;
							Range.VerticalPosition = SpanRange.RangeCollection.Count;
							SpanRange.RangeCollection.Add(Range);
						}
						var Rod = new StirrupRod();
						Rod.Dm = ats.Dm;
						Rod.Strong = _CRodKindConvTable.StirrupKind[ats.Strong];
						Rod.Count = ats.num;
						Rod.MultiNum = 1;
						Rod.Length = ats.length;
						Rod.Pitch = ats.pitch;
						switch (ats.keijou)
						{
							case c.ROD_Z: Rod.Form = StirrupForms.Z; break;
							case c.ROD_YOUSETSU: Rod.Form = StirrupForms.Yousetsu; break;
							case c.ROD_H: Rod.Form = StirrupForms.H; break;
							case c.ROD_U180: Rod.Form = StirrupForms.U180; break;
							case c.ROD_U135: Rod.Form = StirrupForms.U135; break;
							case c.ROD_U110: Rod.Form = StirrupForms.U110; break;
							case c.ROD_U90: Rod.Form = StirrupForms.U90; break;
							case c.ROD_AH: Rod.Form = StirrupForms.AH; break;
							case c.ROD_BE: Rod.Form = StirrupForms.BE; break;
							case c.ROD_E: Rod.Form = StirrupForms.E; break;
							case c.ROD_F: Rod.Form = StirrupForms.F; break;
							case c.ROD_T: Rod.Form = StirrupForms.T; break;

						}

						switch (ats.cat)
						{
							case StirrupCategorys.Captai: Rod.FormType = StirrupFormTypes.Captai; break;
							case StirrupCategorys.UwaStirrup: Rod.FormType = StirrupFormTypes.Stirrup; break;
							case StirrupCategorys.Stirrup: Rod.FormType = StirrupFormTypes.Stirrup; break;
							case StirrupCategorys.Nakago: Rod.FormType = StirrupFormTypes.Nakago; break;
							case StirrupCategorys.Habadome: Rod.FormType = StirrupFormTypes.Habadome; break;
							case StirrupCategorys.TsuriageHorizon: Rod.FormType = StirrupFormTypes.Habadome; break;
							case StirrupCategorys.UwaNakago: Rod.FormType = StirrupFormTypes.Nakago; break;
						}

						switch (Rod.Form)
						{
							case StirrupForms.Z:
							case StirrupForms.H:
							case StirrupForms.U90:
							case StirrupForms.U110:
							case StirrupForms.U135:
							case StirrupForms.U180:
							case StirrupForms.Yousetsu:
								Rod.Hataraki.Horizon = ats.work[0];
								Rod.Hataraki.Vertical = ats.work[1];
								break;
							default:
								switch (Rod.FormType)
								{
									case StirrupFormTypes.Captai:
									case StirrupFormTypes.Habadome:
										Rod.Hataraki.Horizon = ats.work[0]; break;
									case StirrupFormTypes.Nakago:
									case StirrupFormTypes.Stirrup:
										Rod.Hataraki.Vertical = ats.work[0]; break;


								}
								break;
						}

						if (Rod.FormType == StirrupFormTypes.Captai && Rod.Form == StirrupForms.U180)
						{
							Rod.FormType = StirrupFormTypes.Stirrup;
							Rod.Form = StirrupForms.U180RV;
						}

						Rod.SetRodLength();

						Range.RodCollection.Add(Rod);
					}
				}
			}


		}

		private GirderDirectios ConvertAxis(List<AxisGuide> AxisGuides, List<LabelGuide> LabelGuides)
		{
			int span = _CSpan.GetGirBodyIndex(_CBlock[_iBlockIndex].GirBodyList[0]);
			if (span == -1) return GirderDirectios.Empty;
			int dmt = -_CSpan[span].Side[c.START].p1; //起点

			GirderDirectios Direction;

			List<AxisGuide> AxisList;

			if (_CBlock[_iBlockIndex].Dir == c.X)
			{
				Direction = GirderDirectios.X;
				AxisList = _AxisListX;
			}
			else
			{
				Direction = GirderDirectios.Y;
				AxisList = _AxisListY;
			}

			for (int sp = 0; sp < _CBlock[_iBlockIndex].GirBodyMax; sp++)
			{
				span = _CSpan.GetGirBodyIndex(_CBlock[_iBlockIndex].GirBodyList[sp]);
				if (span == -1) continue;

				var axname = _CSpan[span].Side[c.START].AxisName;
				var item = AxisList.Find(a => a.Name == axname);
				if (item != null)
				{
					if (AxisGuides.Exists(a => a.Name == item.Name) == false) AxisGuides.Add(item);
				}

				axname = _CSpan[span].Side[c.END].AxisName;
				item = AxisList.Find(a => a.Name == axname);
				if (item != null)
				{
					if (AxisGuides.Exists(a => a.Name == item.Name) == false) AxisGuides.Add(item);
				}

				int pos = dmt + (_CSpan[span].Side[c.START].p2 + _CSpan[span].Side[c.END].p1) / 2;
				string ListName = _CSpan[span].ListName;
				LabelGuides.Add(new LabelGuide { point = pos, Name = ListName });

			}
			foreach (var ax in AxisGuides) ax.point += dmt;

			return Direction;
		}

		private void ConvertLabelTip(GirderRod0 Girder, List<LabelTip> LabelTips)
		{
			var Uwa = Girder.Data.FindAll(r => r.GirderCategory == GirderCategorys.Uwa);
			if (Uwa.Count != 0)
			{
				int level = Uwa.Max(r => r.Level);
				for (int lv = 0; lv <= level; lv++)
				{
					var item = Uwa.FindAll(l => l.Level == lv);
					if (item.Count != 0)
					{
						string strLevel = "上筋 "+(lv + 1).ToString();
						int column = item.Min(c => c.Column);
						LabelTips.Add(new LabelTip { point = -800, Name = strLevel, Column = column });
					}
				}
			}

			var Hara = Girder.Data.FindAll(r => r.GirderCategory == GirderCategorys.Hara);
			if (Hara.Count != 0)
			{
				int level = Hara.Max(r => r.Level);
				for (int lv = 0; lv <= level; lv++)
				{
					var item = Hara.FindAll(l => l.Level == lv);
					if (item.Count != 0)
					{
						string strLevel = "腹筋 " + (lv + 1).ToString();
						int column = item.Min(c => c.Column);
						LabelTips.Add(new LabelTip { point = -800, Name = strLevel, Column = column });
					}
				}
			}


			var Shita = Girder.Data.FindAll(r => r.GirderCategory == GirderCategorys.Shita);
			if (Shita.Count != 0)
			{
				int level = Shita.Max(r => r.Level);
				for (int lv = 0; lv <= level; lv++)
				{
					var item = Shita.FindAll(l => l.Level == lv);
					if (item.Count != 0)
					{
						string strLevel = "下筋 " + (level - lv + 1).ToString();
						int column = item.Min(c => c.Column);
						LabelTips.Add(new LabelTip { point = -800, Name = strLevel, Column = column });
					}
				}
			}

			var Hojo = Girder.Data.FindAll(r => r.GirderCategory == GirderCategorys.Hojo);
			if (Hojo.Count != 0)
			{
				int level = Hojo.Max(r => r.Level);
				for (int lv = 0; lv <= level; lv++)
				{
					var item = Hojo.FindAll(l => l.Level == lv);
					if (item.Count != 0)
					{
						string strLevel = "補助筋 " + (lv + 1).ToString();
						int column = item.Min(c => c.Column);
						LabelTips.Add(new LabelTip { point = -800, Name = strLevel, Column = column });
					}
				}
			}



		}

		private void WriteGirderData(List<int> Body, List<int> Guide, GirderRod0 Girder, Stirrup0 SGirStirrup,
			List<AxisGuide> AxisGuides, List<LabelGuide> LabelGuides, List<LabelTip> LabelTips)
		{
			Girder.DataWrite(_strNewDataPath, Body, Guide, AxisGuides, LabelGuides, LabelTips);
			SGirStirrup.DataWrite(_strNewStirrupPath);
		}
	}


	public class RodKindConvTable
	{
		public RodStrongs[] MainRodKind = new RodStrongs[5] { RodStrongs.D, RodStrongs.D, RodStrongs.D, RodStrongs.D, RodStrongs.D };
		public StirrupStrongs[] StirrupKind = new StirrupStrongs[5] { StirrupStrongs.D, StirrupStrongs.D, StirrupStrongs.D, StirrupStrongs.D, StirrupStrongs.D };
	}

}
