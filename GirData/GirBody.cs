using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ATSCommon;
using System.Windows.Forms;
using System.Drawing;

namespace GirData
{

	public enum HaunchTypes { Slant = 0, Rectangle = 1, Trapezoid = 2 }
	
	public enum OrderDirections { Forward = 0, Reverse = 1 }
	public enum AngleTypes { RightAngle = 0, SlantAngle = 1 }

	public enum TeityakuNigeTypes { Nige = 0, Touei = 1 }

	public enum GirBodyUtitugis { ListSpec = 0, Body = 1, OldVer = 2 } //List:リスト・仕様に従う/Body:躯体に定義/OldVer:旧バージョンの動作

	public enum ObjectTypes { Pil = 0, Girder = 1, Canty = 2 }//部材のタイプ　0:柱、1:梁、2:キャンティ
	public enum SidePosTypes { InSide = 0, OutSide = 1 } //内端・外端を表す [0]:内端 [1]:外端


	////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
	/// <summary>
	/// 梁のブロックのデータクラス
	/// </summary>
	public class GirBlock
	{
		public string Filename;

		/// <summary>
		/// コンストラクタ
		/// </summary>
		/// <param name="ArrayMax">配列数</param>
		public GirBlock()
		{
			Data = new List<DataArray>();
		}

		/// <summary>
		/// インデクサ
		/// </summary>
		public DataArray this[int index]
		{
			get
			{
				if (index < 0 || index >= Data.Count)
				{
					throw new Exception("GirBlockで境界外のインデックスが指定されました。");
				}
				return Data[index];
			}
		}

		//-------------------------------------------------------------------------------------------------------------------
		#region データ部分
		public int DataMax
		{
			get { return Data.Count; }
		}
		public List<DataArray> Data;
		public class DataArray
		{
			public DataArray()
			{
				for(int i=0;i<c.GIR_BAIKAKE_MAX;i++) Baikake[i]=new BaikakeBase();
			}
	
			public int Num; //ブロックナンバー
			public int MotoBlockNum; // 0で元：1以上で倍賭けブロック
			public string FlorName; //階の名前
			public int Dir; //方向 X Y
			public int GirBodyMax;
			public int[] GirBodyList = new int[c.GIR_SPAN_MAX];

			//倍掛けの情報
			public int BaikakeMax;
			public class BaikakeBase
			{
				public int x1, y1, x2, y2;

				public BaikakeBase Clone()
				{
					return (BaikakeBase)this.MemberwiseClone();
				}
			}
			public BaikakeBase[] Baikake = new BaikakeBase[c.GIR_BAIKAKE_MAX];

			public int SBaikakeMax;
			public int[] SBaikakeList = new int[c.GIR_BAIKAKE_MAX];
			
			//最後に編集された時刻
			public string LastModifyTime;
			public void SetModifyTime()
			{
				DateTime time = DateTime.Now;
				LastModifyTime = time.ToFileTime().ToString();
			}

			//レイヤーの情報
			public int Layer = 0;

			public List<GirBody.DataArray> GetSpanList(GirBody CSpan)
			{
				var Spans = new List<GirBody.DataArray>();
				for (int i = 0; i < GirBodyMax; i++)
				{
					var ID = GirBodyList[i];
					var span = CSpan.GetGirBody(ID);
					Spans.Add(span);
				}

				return Spans;
			}

			public BlockPCTypes BlockPCType = BlockPCTypes.Normal;

			public static bool Compare(DataArray a, DataArray b)
			{
				if (a.Num != b.Num) return false;
				if (a.Layer != b.Layer) return false;
				if (a.BlockPCType != b.BlockPCType) return false;
				if (a.GirBodyMax != b.GirBodyMax) return false;
				{
					var ida = a.GirBodyList.Take(a.GirBodyMax).ToList();
					var idb = b.GirBodyList.Take(b.GirBodyMax).ToList();

					for (var i = 0; i < ida.Count; i++) if (ida[i] != idb[i]) return false;
				}
				return true;
			}


			public DataArray Clone()
			{
				var item = (DataArray)this.MemberwiseClone();
				item.GirBodyList= new int[c.GIR_SPAN_MAX];
				item.Baikake= new BaikakeBase[c.GIR_BAIKAKE_MAX];
				item.SBaikakeList= new int[c.GIR_BAIKAKE_MAX];

				for (int i = 0; i < c.GIR_SPAN_MAX; i++) item.GirBodyList[i] = this.GirBodyList[i];
				for(int i = 0; i < c.GIR_BAIKAKE_MAX; i++)
				{
					item.Baikake[i] = this.Baikake[i].Clone();
					item.SBaikakeList[i] = this.SBaikakeList[i];
				}

				return item;
			}
		}
		#endregion データ部分の終わり
		//-------------------------------------------------------------------------------------------------------------------

		#region メソッド

		////////////////////n/////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 新しいデータを作成してインデックスを返す
		/// </summary>
		/// <returns></returns>
		public int AddNewDataArray()
		{
			DataArray NewData = new DataArray();
			Data.Add(NewData);

			int index = Data.IndexOf(NewData);

			return index;
		}

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データのコピー
		/// </summary>
		/// <param name="Distination"></param>
		/// <param name="Source"></param>
		public void CopyData(int Distination, int Source)
		{
			int d = Distination, s = Source;

			Data[d].Num = Data[s].Num;
			Data[d].MotoBlockNum = Data[s].MotoBlockNum;
			Data[d].FlorName = Data[s].FlorName;
			Data[d].Dir = Data[s].Dir;
			Data[d].GirBodyMax = Data[s].GirBodyMax;
			for (int i = 0; i < Data[s].GirBodyMax; i++) Data[d].GirBodyList[i] = Data[s].GirBodyList[i];

			Data[d].BaikakeMax=Data[s].BaikakeMax;
			for (int i = 0; i < Data[s].BaikakeMax; i++)
			{
				Data[d].Baikake[i].x1 = Data[s].Baikake[i].x1;
				Data[d].Baikake[i].y1=Data[s].Baikake[i].y1;
				Data[d].Baikake[i].x2=Data[s].Baikake[i].x2;
				Data[d].Baikake[i].y2=Data[s].Baikake[i].y2;
			}

			Data[d].SBaikakeMax=Data[s].SBaikakeMax;
			for (int i = 0; i < Data[s].SBaikakeMax; i++) Data[d].SBaikakeList[i] = Data[s].SBaikakeList[i];

			Data[d].LastModifyTime = Data[s].LastModifyTime;

			Data[d].Layer = Data[s].Layer;
			Data[d].BlockPCType = Data[s].BlockPCType;
		}

		public void CopyData(DataArray Des, DataArray Src)
		{
			Des.Num = Src.Num;
			Des.MotoBlockNum = Src.MotoBlockNum;
			Des.FlorName = Src.FlorName;
			Des.Dir = Src.Dir;
			Des.GirBodyMax = Src.GirBodyMax;
			for (int i = 0; i < Src.GirBodyMax; i++) Des.GirBodyList[i] = Src.GirBodyList[i];

			Des.BaikakeMax = Src.BaikakeMax;
			for (int i = 0; i < Src.BaikakeMax; i++)
			{
				Des.Baikake[i].x1 = Src.Baikake[i].x1;
				Des.Baikake[i].y1 = Src.Baikake[i].y1;
				Des.Baikake[i].x2 = Src.Baikake[i].x2;
				Des.Baikake[i].y2 = Src.Baikake[i].y2;
			}

			Des.SBaikakeMax = Src.SBaikakeMax;
			for (int i = 0; i < Src.SBaikakeMax; i++) Des.SBaikakeList[i] = Src.SBaikakeList[i];

			Des.LastModifyTime = Src.LastModifyTime;

			Des.Layer = Src.Layer;
			Des.BlockPCType = Src.BlockPCType;
		}


		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データの削除
		/// </summary>
		/// <param name="index"></param>
		public void DeleteData(int index)
		{
			Data.RemoveAt(index);
		}


		public bool CompareData(DataArray Des, DataArray Src)
		{
			if (Des.Num != Src.Num) return false;
			if (Des.MotoBlockNum != Src.MotoBlockNum) return false;
			if (Des.FlorName != Src.FlorName) return false;
			if (Des.Dir != Src.Dir) return false;
			if (Des.GirBodyMax != Src.GirBodyMax) return false;
			for (int i = 0; i < Src.GirBodyMax; i++) if (Des.GirBodyList[i] != Src.GirBodyList[i]) return false;

			if (Des.BaikakeMax != Src.BaikakeMax) return false;
			for (int i = 0; i < Src.BaikakeMax; i++)
			{
				if (Des.Baikake[i].x1 != Src.Baikake[i].x1) return false;
				if (Des.Baikake[i].y1 != Src.Baikake[i].y1) return false;
				if (Des.Baikake[i].x2 != Src.Baikake[i].x2) return false;
				if (Des.Baikake[i].y2 != Src.Baikake[i].y2) return false;
			}

			if (Des.SBaikakeMax != Src.SBaikakeMax) return false;
			for (int i = 0; i < Src.SBaikakeMax; i++) if (Des.SBaikakeList[i] != Src.SBaikakeList[i]) return false;

			if (Des.Layer != Src.Layer) return false;
			if (Des.BlockPCType != Src.BlockPCType) return false;

			return true;
		}


		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// ファイルの読み込み
		/// </summary>
		/// <param name="Filename">ファイルのパス</param>
		/// <returns>結果</returns>
		public bool DataRead(string Filename)
		{
			DataReadWrite.DataRead DR = new DataReadWrite.DataRead();


			Data.Clear();

			if (DR.Open(Filename) == false) return false;

			string name,str;
			int num; float fnum;
			int index = 0, count = 0, co = 0;

			while (DR.dRead(out name, out str, out num, out fnum))
			{
				if (name == "BlockMax")
				{
					for (int i = 0; i < num; i++) AddNewDataArray();
				}
				if (name == "No.") index = num;
				if (name == "Num") Data[index].Num = num;
				if (name == "MotoBlockNum") Data[index].MotoBlockNum = num;
				if (name == "Flor") Data[index].FlorName = str;
				if (name == "Dir") Data[index].Dir = num;

				if (name == "LastModifyTime") Data[index].LastModifyTime = str;

				if (name == "GirBodyMax") Data[index].GirBodyMax = num;

				if (name == "GirBodyIndex") count = num;
				if (name == "GirBodyList") Data[index].GirBodyList[count] = num;

				if (name == "BaikakeMax") Data[index].BaikakeMax = num;
				if (name == "co") co = num;
				if (name == "BaikakeX1") Data[index].Baikake[co].x1 = num;
				if (name == "BaikakeY1") Data[index].Baikake[co].y1 = num;
				if (name == "BaikakeX2") Data[index].Baikake[co].x2 = num;
				if (name == "BaikakeY2") Data[index].Baikake[co].y2 = num;
				if (name == "SBaikakeMax") Data[index].SBaikakeMax = num;
				if (name == "SBaikakeList") Data[index].SBaikakeList[co] = num;

				if (name == "Layer") Data[index].Layer = num;
				if (name == "BlockPCType") Data[index].BlockPCType = (BlockPCTypes)num;

			}

			DR.Close();
			return true;
		}


		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データの書き込み
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool DataWrite(string Filename)
		{
			DataReadWrite.DataWrite DW = new DataReadWrite.DataWrite();

			if(DW.Open(Filename)==false) return false;

			int max=0;

			DW.dString("::GirBlock format Version 1.00::");
			DW.dEnter();
			for (int i = 0; i < DataMax; i++) if (Data[i].Num > 0) max++;
			DW.dWrite("BlockMax", max, 5);
			DW.dEnter();
			for (int i = 0, count = 0; i < DataMax; i++)
			{
				if (Data[i].Num <= 0) continue;
				DW.dString("-------------------------------------------------------------------------------------------");
				DW.dEnter();
				DW.dWrite("No.", count, 5);
				DW.dWrite("Num", Data[i].Num, 5);
				DW.dWrite("MotoBlockNum", Data[i].MotoBlockNum, 5);
				DW.dWrite("Flor", Data[i].FlorName, 10);
				DW.dWrite("Dir", Data[i].Dir, 3);
				DW.dEnter();
				DW.dWrite("LastModifyTime", Data[i].LastModifyTime, 30);
				DW.dEnter();
				DW.dWrite("GirBodyMax", Data[i].GirBodyMax, 5);
				DW.dEnter();
				for (int j = 0; j < Data[i].GirBodyMax; j++)
				{
					DW.dWrite("GirBodyIndex", j, 3);
					DW.dWrite("GirBodyList", Data[i].GirBodyList[j], 5);
					DW.dEnter();
				}
				DW.dWrite("BaikakeMax", Data[i].BaikakeMax, 3);
				DW.dEnter();
				for (int j = 0; j < Data[i].BaikakeMax; j++)
				{
					DW.dWrite("co", j, 3);
					DW.dWrite("BaikakeX1", Data[i].Baikake[j].x1, 5);
					DW.dWrite("BaikakeY1", Data[i].Baikake[j].y1, 5);
					DW.dWrite("BaikakeX2", Data[i].Baikake[j].x2, 5);
					DW.dWrite("BaikakeY2", Data[i].Baikake[j].y2, 5);
					DW.dEnter();
				}
				DW.dWrite("SBaikakeMax", Data[i].SBaikakeMax, 3);
				DW.dEnter();
				for (int j = 0; j < Data[i].SBaikakeMax; j++)
				{
					DW.dWrite("co", j, 3);
					DW.dWrite("SBaikakeList", Data[i].SBaikakeList[j], 5);
					DW.dEnter();
				}

				DW.dWrite("Layer", Data[i].Layer, 3);
				DW.dWrite("BlockPCType", (int)Data[i].BlockPCType, 3);


				DW.dEnter();

				count++;
			}

			DW.Close();

			return true;



		}


		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// ブロックのインデックスを返す
		/// </summary>
		/// <param name="num"></param>
		/// <returns></returns>
		public int GetBlockIndex(int num)
		{
			for (int i = 0; i < DataMax; i++)
			{
				if (Data[i].Num == num) return i;
			}

			return -1;
		}

		#endregion

		public GirBlock Clone()
		{
			var item = (GirBlock)this.MemberwiseClone();
			item.Data = new List<DataArray>();
			foreach (var data in this.Data) item.Data.Add(data.Clone());

			return item;
		}

		#region UnDo

		private List<List<DataArray>> _buffer = new List<List<DataArray>>();

		public void Stack()
		{
			var data = new List<DataArray>();
			foreach (var dataarray in this.Data) data.Add(dataarray.Clone());

			_buffer.Add(data);
			if (_buffer.Count > 20)
			{
				_buffer.Remove(_buffer.First());
			}
		}

		public void UnDo()
		{
			if (_buffer.Count != 0)
			{
				this.Data = new List<DataArray>();
				this.Data = _buffer.Last();
				_buffer.Remove(this.Data);
			}
		}

		public void UnDoClear()
		{
			_buffer.Clear();
		}

		#endregion

	}


	////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
	/// <summary>
	/// 梁の躯体のデータクラス
	/// </summary>
	public class GirBody
	{
		public string Filename;

		/// <summary>
		/// コンストラクタ
		/// </summary>
		/// <param name="ArrayMax">配列数</param>
		public GirBody()
		{
			Data = new List<DataArray>();
		}

		/// <summary>
		/// インデクサ
		/// </summary>
		public DataArray this[int index]
		{
			get
			{
				if (index < 0 || index >= Data.Count)
				{
					throw new Exception("GirBodyに境界外のインデックスが指定されました。");
				}
				return Data[index];
			}
		}

		//------------------------------------------------------------------------------------------------------------------
		//
		#region GirBodyデータ

		public int DataMax
		{
			get { return Data.Count; }
		}
		public List<DataArray> Data;

		public class DataArray
		{
			public DataArray()
			{
				Side[c.START] = new SideBase();
				Side[c.END] = new SideBase();
				SlantSide[c.START] = new SlantSideBase();
				SlantSide[c.END] = new SlantSideBase();
			}

			//-------------------------------------------------------------------------------------------
			#region 共通
			public int num;
			public int BlockNum; //親となるブロックの番号
			public string FlorName; //階の名称
			public string ListName; //リスト名称
			public string AxisName; //基準となる軸名
			public int Dir; // 方向 X Y
			public int x1, y1, x2, y2; //座標
			public int level;  //レベル
			public int length; //内法
			public int DivideType; //振分けタイプ
			public int Divide; //振分け
			public int ConstructionSection = 0; //工区

			public class SideBase
			{
				public TeityakuBase[] Teityaku = new TeityakuBase[2]; //Uwa,Shita
				public YotyouBase[] Yotyou = new YotyouBase[2]; //Uwa,Shita
				public HaunchBase Haunch;
				public SideBase()
				{
					for (int i = 0; i < 2; i++)
					{
						Teityaku[i] = new TeityakuBase();
						Yotyou[i] = new YotyouBase();
					}
					Haunch = new HaunchBase();
				}

				public ObjectTypes ObjectType; //部材のタイプ　0:柱、1:梁、2:キャンティ
				public int Num; //支持部材の柱番号、梁番号
				public string AxisName; //支持張りの基礎となる軸
				public int DivideType; //キャンティーや仮の梁だった場合の振分けタイプ
				public int Divide; //振分け値
				public int Wideth; //部材の幅(支持部材の幅ではないので注意！)
				public int SideType; //端部タイプ(梁リストのタイプを表す)
				public int p1, p2; //仮の支持張りの座標


				//端部の位置(内部処理用:初期表示用)
				public SidePosTypes SidePos; //内端・外端を表す [0]:内端 [1]:外端
				#region SidePosition
				//端部の位置(計算用)
				// 0:独立基礎:外端
				// 1:独立基礎:内端
				// 2:ベタ基礎:外端
				// 3:ベタ基礎:内端
				// 4:一般階  :外端
				// 5:一般階  :内端
				// 6:最上階  :外端
				// 7:最上階  :内端
				// 8:小梁基礎:外端
				// 9:小梁基礎:内端
				//10:小梁一般:外端
				//11:小梁一般:内端
				public int SidePosition; //0～11::端部の位置(独立基礎外端など)
				#endregion
				public ListUseTeityakuTypes UseTeityakuType = ListUseTeityakuTypes.Spec1; //定着(1)、(2)どちらを使用するか(状態保存用)
			
				//--定着
				public class TeityakuBase
				{
					public TeityakuBase()
					{
						for (int i = 0; i < 2; i++) Order[i] = new TeiOrderBase();
					}
					public TeiOrderBase[] Order = new TeiOrderBase[2]; //Primary,Secondary


					public TeityakuBase Clone()
					{
						var item = (TeityakuBase)this.MemberwiseClone();
						item.Order = new TeiOrderBase[2];
						item.Order[0] = this.Order[0].Clone();
						item.Order[1] = this.Order[1].Clone();

						return item;
					}
				}
				//--余長
				public class YotyouBase
				{
					public YotyouBase()
					{
						for (int i = 0; i < 2; i++) Order[i] = new YoOrderBase();
					}
					public YoOrderBase[] Order = new YoOrderBase[2]; //Side,Center

					public YotyouBase Clone()
					{
						var item = (YotyouBase)this.MemberwiseClone();
						item.Order = new YoOrderBase[2];
						item.Order[0] = this.Order[0].Clone();
						item.Order[1] = this.Order[1].Clone();

						return item;
					}
				}
				//--ハンチ
				public class HaunchBase
				{
					public HaunchTypes HaunchType; //ハンチタイプ
					public int TrapezoidRange; //ハンチタイプがTrapezoidのときの面からの距離

					public HaunchBase Clone()
					{
						return (HaunchBase)this.MemberwiseClone();
					}
				}
				//--Stirrup 内法
				public class StirrupUchinoriBase
				{
					public bool Enable = false; // Trueで指定
					public int Uchinori = 0;

					public StirrupUchinoriBase Clone()
					{
						var item = (StirrupUchinoriBase)this.MemberwiseClone();
						return item;
					}
				}
				public StirrupUchinoriBase StirrupUchinori = new StirrupUchinoriBase();


				public bool IsTmpGir()
				{
					return this.ObjectType == ObjectTypes.Girder && this.Num <= 0;
				}


				/// <summary>
				/// クローン
				/// </summary>
				public SideBase Clone()
				{
					var item = (SideBase)this.MemberwiseClone();
					item.Teityaku = new TeityakuBase[2];
					item.Teityaku[0] = this.Teityaku[0].Clone();
					item.Teityaku[1] = this.Teityaku[1].Clone();
					item.Yotyou = new YotyouBase[2];
					item.Yotyou[0] = this.Yotyou[0].Clone();
					item.Yotyou[1] = this.Yotyou[1].Clone();
					item.Haunch = this.Haunch.Clone();
					item.StirrupUchinori = this.StirrupUchinori.Clone();

					return item;
				}
			}
			public SideBase[] Side = new SideBase[2]; // START , END

			//キャンティ
			public class CantyBase
			{
				public CantyBase()
				{
					for (int i = 0; i < 2; i++) Teityaku[i] = new TeityakuBase();
				}

				public TeityakuBase[] Teityaku = new TeityakuBase[2]; //0:上筋 1:下筋
				public YotyouBase Yotyou = new YotyouBase();
				public SentanBase Sentan = new SentanBase();

				public class TeityakuBase
				{
					public TeityakuBase()
					{
						for (int i = 0; i < 2; i++) Order[i] = new TeiOrderBase();
					}
					public TeiOrderBase[] Order = new TeiOrderBase[2]; // 0:Primary 1:Secondary

					public TeityakuBase Clone()
					{
						var item = (TeityakuBase)this.MemberwiseClone();
						item.Order = new TeiOrderBase[2];
						item.Order[0] = this.Order[0].Clone();
						item.Order[1] = this.Order[1].Clone();

						return item;
					}

				}
				public class YotyouBase
				{
					public CantyPosTypes Lo_pos; // 0:2/3Lo  1:1/2Lo
					public int yotyou;

					public YotyouBase Clone()
					{
						return (YotyouBase)this.MemberwiseClone();
					}
				}
				public class SentanBase
				{
					public int Nige; //先端部のテールの逃げ

					public SentanBase Clone()
					{
						return (SentanBase)this.MemberwiseClone();
					}
				}

				public CantyBase Clone()
				{
					var item = (CantyBase)this.MemberwiseClone();
					item.Teityaku = new TeityakuBase[2];
					item.Teityaku[0] = this.Teityaku[0].Clone();
					item.Teityaku[1] = this.Teityaku[1].Clone();
					item.Yotyou = this.Yotyou.Clone();
					item.Sentan = this.Sentan.Clone();

					return item;
				}

			}
			public CantyBase Canty = new CantyBase();

			//スターラップの継ぎ手が有った場合のデータ
			public class UtitugiBase
			{
				public GirBodyUtitugis UtitugiMode = GirBodyUtitugis.OldVer;
				public class OldVersionBase
				{
					public bool Exist; //継ぎ手が有る場合はTRUE
					public int JointLength; //ジョイント部分のラップ長さ
					public int Taiatsu; //耐圧版の厚さ

					public OldVersionBase Clone()
					{
						return (OldVersionBase)this.MemberwiseClone();
					}
				}
				public OldVersionBase Oldversion = new OldVersionBase();

				public StirrupUtitugiPosition[] Side = new StirrupUtitugiPosition[]{
					new StirrupUtitugiPosition(),
					new StirrupUtitugiPosition(),
					new StirrupUtitugiPosition()};

				public StirrupUtitugiPosition Start
				{
					get
					{
						return Side[0];
					}
				}
				public StirrupUtitugiPosition Center
				{
					get
					{
						return Side[2];
					}
				}
				public StirrupUtitugiPosition End
				{
					get
					{
						return Side[1];
					}
				}

				public UtitugiBase Clone()
				{
					var item = (UtitugiBase)this.MemberwiseClone();
					item.Oldversion = new OldVersionBase();
					item.Oldversion = this.Oldversion.Clone();
					item.Side = new StirrupUtitugiPosition[3];
					item.Side[0] = this.Side[0].Clone();
					item.Side[1] = this.Side[1].Clone();
					item.Side[2] = this.Side[2].Clone();

					return item;
				}
			}
			public UtitugiBase Utitugi = new UtitugiBase();

			//かぶり厚さ(施工向)
			public class KaburiBase
			{
				public class WidBase
				{
					public int type; //タイプ
					public int b; //幅

					public WidBase Clone()
					{
						var item = (WidBase)this.MemberwiseClone();
						return item;
					}
				}
				public WidBase Wid = new WidBase();
				public class HiBase
				{
					public int type; //タイプ
					public int b; //高さ
					public int Low;
					public int Hi
					{
						get
						{
							return b - Low;
						}
					}
					public HiBase Clone()
					{
						var item = (HiBase)this.MemberwiseClone();
						return item;
					}
				}
				public HiBase Hight = new HiBase();

				public KaburiBase Clone()
				{
					var item = (KaburiBase)this.MemberwiseClone();
					item.Wid = new WidBase();
					item.Wid = this.Wid.Clone();
					item.Hight = new HiBase();
					item.Hight = this.Hight.Clone();
					return item;
				}

			}
			public KaburiBase Kaburi = new KaburiBase();

			//ダボ名称
			public string[] DaboName = new string[3];
			public string[] DaboTsuriageName = new string[3];
			public string[] DaboHabadomeName = new string[3];

			//機械継手の場合のカプラタイプ
			public CouplerType CouplerType = CouplerType.None;

			// PC
			public class PCBase
			{
				public SpanPCTypes SpanPCType = SpanPCTypes.Side;
				public EndPilJoints EndPilJoint = EndPilJoints.Non;
				public PCJoint[] Side = new PCJoint[] { new PCJoint(), new PCJoint() };
				public PCJointCenter Center = new PCJointCenter();

				public PCBase Clone()
				{
					var item = (PCBase)this.MemberwiseClone();
					item.Side = new PCJoint[2];
					item.Side[c.START] = this.Side[c.START].Clone();
					item.Side[c.END] = this.Side[c.END].Clone();
					item.Center = this.Center.Clone();

					return item;
				}

			}
			public PCBase CPCJoint = new PCBase();

			#endregion
			//-------------------------------------------------------------------------------------------
			#region 斜め

			public AngleTypes AngleType = AngleTypes.RightAngle; //垂直・斜め //Hrizon
			public AngleTypes AngleType_Vertical = AngleTypes.RightAngle; //垂直・斜め //Vartical
			public AngleTypes AngleType_Total
			{
				get
				{
					if (AngleType == AngleTypes.SlantAngle) return AngleTypes.SlantAngle;
					if (AngleType_Vertical == AngleTypes.SlantAngle) return AngleTypes.SlantAngle;
					return AngleTypes.RightAngle;
				}
			}
			public OrderDirections OrderDirection = OrderDirections.Forward; //順方向・逆方向
			public int rx1, ry1, rx2, ry2;
			public int[] Vertical_Level = new int[2]; //保存出来てない
			public int BodyWid; //斜め用躯体幅
			public int Uchinori; //梁の内法
			public int Uchinori_Vertical; //梁の内法
			public int Uchinori_Total
			{
				get
				{
					if (AngleType == AngleTypes.RightAngle)
					{
						int uchinori = 0;
						if (Dir == c.X) uchinori = Math.Abs(x2 - x1);
						else uchinori = Math.Abs(y2 - y1);

						if (AngleType_Vertical == AngleTypes.RightAngle)
						{
							return uchinori; //使わない
						}
						else
						{
							var hi = Math.Abs(Vertical_Level[0] - Vertical_Level[1]);
							return (int)Math.Round(Math.Sqrt(uchinori * uchinori + hi * hi));
						}
					}
					else
					{
						int uchinori = Uchinori;

						if (AngleType_Vertical == AngleTypes.RightAngle)
						{
							return Uchinori;
						}
						else
						{
							var hi = Math.Abs(Vertical_Level[0] - Vertical_Level[1]);
							return (int)Math.Round(Math.Sqrt(uchinori * uchinori + hi * hi));
						}

					}
				}
			}

			public class SlantSideBase
			{
				public bool bIsCantilever = false;
				public int rx1, ry1, rx2, ry2; //入力でのみ使用する
				public int wid; //支持幅 重要なのはこの部分
				public int CoreDivideType = 1; //芯振り分けのタイプ
				public void GetWid()
				{
					int dx = Math.Abs(rx2 - rx1);
					int dy = Math.Abs(ry2 - ry1);
					wid =(int)( Math.Sqrt(Math.Pow(dx, 2) + Math.Pow(dy, 2))+0.5);
				}

				public SlantSideBase Clone()
				{
					var item = (SlantSideBase)this.MemberwiseClone();
					return item;
				}
			}
			public SlantSideBase[] SlantSide = new SlantSideBase[2];

			#endregion
			//-------------------------------------------------------------------------------------------

			public DataArray Clone()
			{
				var item = (DataArray)this.MemberwiseClone();
				item.Side = new SideBase[2];
				item.Side[0] = this.Side[0].Clone();
				item.Side[1] = this.Side[1].Clone();
				item.Canty = this.Canty.Clone();
				item.Utitugi = this.Utitugi.Clone();
				item.Kaburi = this.Kaburi.Clone();
				item.DaboName = new string[3];
				item.DaboTsuriageName = new string[3];
				item.DaboHabadomeName = new string[3];
				for (int i = 0; i < 3; i++)
				{
					item.DaboName[i] = this.DaboName[i];
					item.DaboTsuriageName[i] = this.DaboTsuriageName[i];
					item.DaboHabadomeName[i] = this.DaboHabadomeName[i];
				}
				item.CPCJoint = this.CPCJoint.Clone();
				item.SlantSide = new SlantSideBase[2];
				item.SlantSide[0] = this.SlantSide[0].Clone();
				item.SlantSide[1] = this.SlantSide[1].Clone();

				return item;
			}
		}


		public GirBody Clone()
		{
			var item = (GirBody)this.MemberwiseClone();
			item.Data = new List<DataArray>();
			foreach (var data in this.Data) item.Data.Add(data.Clone()); 

			return item;
		}

		#endregion GirBodyデータ
		//
		//------------------------------------------------------------------------------------------------------------------

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 新しいデータを作成してインデックスを返す
		/// </summary>
		/// <returns></returns>
		public int AddNewDataArray()
		{
			DataArray NewData = new DataArray();
			Data.Add(NewData);

			int index = Data.IndexOf(NewData);

			return index;
		}


		public void CopyData(int Destination, int Source)
		{
			CopyData(Data[Destination], Data[Source]);
		}

		public void CopyData(DataArray Des, DataArray Src)
		{
			Des.num = Src.num;
			Des.BlockNum = Src.BlockNum;
			Des.FlorName = Src.FlorName;
			Des.ListName = Src.ListName;
			Des.AxisName = Src.AxisName;
			Des.Dir = Src.Dir;
			Des.x1 = Src.x1;
			Des.y1 = Src.y1;
			Des.x2 = Src.x2;
			Des.y2 = Src.y2;
			Des.level = Src.level;
			Des.length = Src.length;
			Des.DivideType = Src.DivideType;
			Des.Divide = Src.Divide;
			Des.Uchinori = Src.Uchinori;
			Des.Uchinori_Vertical = Src.Uchinori_Vertical;
			Des.ConstructionSection = Src.ConstructionSection;
			for (int sid = c.START; sid <= c.END; sid++)
			{
				Des.Side[sid].ObjectType = Src.Side[sid].ObjectType;
				Des.Side[sid].Num = Src.Side[sid].Num;
				Des.Side[sid].AxisName = Src.Side[sid].AxisName;
				Des.Side[sid].DivideType = Src.Side[sid].DivideType;
				Des.Side[sid].Divide = Src.Side[sid].Divide;
				Des.Side[sid].Wideth = Src.Side[sid].Wideth;
				Des.Side[sid].SideType = Src.Side[sid].SideType;
				Des.Side[sid].p1 = Src.Side[sid].p1;
				Des.Side[sid].p2 = Src.Side[sid].p2;
				Des.Side[sid].SidePos = Src.Side[sid].SidePos;
				Des.Side[sid].SidePosition = Src.Side[sid].SidePosition;
				Des.Side[sid].UseTeityakuType = Src.Side[sid].UseTeityakuType;

				Des.Vertical_Level[sid] = Src.Vertical_Level[sid];

				for (int uwa = 0; uwa < 2; uwa++)
				{
					for (int pri = 0; pri < 2; pri++)
					{
						Des.Side[sid].Teityaku[uwa].Order[pri].type = Src.Side[sid].Teityaku[uwa].Order[pri].type;
						Des.Side[sid].Teityaku[uwa].Order[pri].L1 = Src.Side[sid].Teityaku[uwa].Order[pri].L1;
						Des.Side[sid].Teityaku[uwa].Order[pri].L2 = Src.Side[sid].Teityaku[uwa].Order[pri].L2;
						Des.Side[sid].Teityaku[uwa].Order[pri].L3 = Src.Side[sid].Teityaku[uwa].Order[pri].L3;
						Des.Side[sid].Teityaku[uwa].Order[pri].Nige = Src.Side[sid].Teityaku[uwa].Order[pri].Nige;
						Des.Side[sid].Teityaku[uwa].Order[pri].La = Src.Side[sid].Teityaku[uwa].Order[pri].La;
						Des.Side[sid].Teityaku[uwa].Order[pri].NigeType = Src.Side[sid].Teityaku[uwa].Order[pri].NigeType;
					}
				}
				for (int uwa = 0; uwa < 2; uwa++)
				{
					for (int si = 0; si < 2; si++)
					{
						Des.Side[sid].Yotyou[uwa].Order[si].Lo_pos = Src.Side[sid].Yotyou[uwa].Order[si].Lo_pos;
						Des.Side[sid].Yotyou[uwa].Order[si].yotyou = Src.Side[sid].Yotyou[uwa].Order[si].yotyou;
						Des.Side[sid].Yotyou[uwa].Order[si].dPosition= Src.Side[sid].Yotyou[uwa].Order[si].dPosition;
					}
				}

				Des.Side[sid].Haunch.HaunchType = Src.Side[sid].Haunch.HaunchType;
				Des.Side[sid].Haunch.TrapezoidRange = Src.Side[sid].Haunch.TrapezoidRange;

				Des.Side[sid].StirrupUchinori.Enable = Src.Side[sid].StirrupUchinori.Enable;
				Des.Side[sid].StirrupUchinori.Uchinori = Src.Side[sid].StirrupUchinori.Uchinori;

				Des.SlantSide[sid].rx1 = Src.SlantSide[sid].rx1;
				Des.SlantSide[sid].ry1 = Src.SlantSide[sid].ry1;
				Des.SlantSide[sid].rx2 = Src.SlantSide[sid].rx2;
				Des.SlantSide[sid].ry2 = Src.SlantSide[sid].ry2;
				Des.SlantSide[sid].wid = Src.SlantSide[sid].wid;
				Des.SlantSide[sid].bIsCantilever = Src.SlantSide[sid].bIsCantilever;
				Des.SlantSide[sid].CoreDivideType = Src.SlantSide[sid].CoreDivideType;

			}
			Des.Canty.Sentan.Nige = Src.Canty.Sentan.Nige;
			for (int uwa = 0; uwa < 2; uwa++)
			{
				for (int pri = 0; pri < 2; pri++)
				{
					Des.Canty.Teityaku[uwa].Order[pri].type = Src.Canty.Teityaku[uwa].Order[pri].type;
					Des.Canty.Teityaku[uwa].Order[pri].L1 = Src.Canty.Teityaku[uwa].Order[pri].L1;
					Des.Canty.Teityaku[uwa].Order[pri].L2 = Src.Canty.Teityaku[uwa].Order[pri].L2;
					Des.Canty.Teityaku[uwa].Order[pri].L3 = Src.Canty.Teityaku[uwa].Order[pri].L3;
					Des.Canty.Teityaku[uwa].Order[pri].Nige = Src.Canty.Teityaku[uwa].Order[pri].Nige;
					Des.Canty.Teityaku[uwa].Order[pri].La = Src.Canty.Teityaku[uwa].Order[pri].La;
					Des.Canty.Teityaku[uwa].Order[pri].NigeType = Src.Canty.Teityaku[uwa].Order[pri].NigeType;
				}
			}
			Des.Canty.Yotyou.Lo_pos = Src.Canty.Yotyou.Lo_pos;
			Des.Canty.Yotyou.yotyou = Src.Canty.Yotyou.yotyou;

			Des.Utitugi.Oldversion.Exist = Src.Utitugi.Oldversion.Exist;
			Des.Utitugi.Oldversion.JointLength = Src.Utitugi.Oldversion.JointLength;
			Des.Utitugi.Oldversion.Taiatsu = Src.Utitugi.Oldversion.Taiatsu;
			Des.Utitugi.UtitugiMode = Src.Utitugi.UtitugiMode;
			for (int i = 0; i < 3; i++) StirrupUtitugiPosition.Copy(Src.Utitugi.Side[i], Des.Utitugi.Side[i]);

			Des.Kaburi.Wid.type = Src.Kaburi.Wid.type;
			Des.Kaburi.Wid.b = Src.Kaburi.Wid.b;
			Des.Kaburi.Hight.type = Src.Kaburi.Hight.type;
			Des.Kaburi.Hight.b = Src.Kaburi.Hight.b;
			Des.Kaburi.Hight.Low = Src.Kaburi.Hight.Low;

			for (int i = 0; i < 3; i++)
			{
				Des.DaboName[i] = Src.DaboName[i];
				Des.DaboTsuriageName[i] = Src.DaboTsuriageName[i];
				Des.DaboHabadomeName[i] = Src.DaboHabadomeName[i];
			}

			Des.CouplerType = Src.CouplerType;

			Des.AngleType = Src.AngleType;
			Des.AngleType_Vertical = Src.AngleType_Vertical;
			Des.OrderDirection = Src.OrderDirection;
			Des.rx1 = Src.rx1;
			Des.ry1 = Src.ry1;
			Des.rx2 = Src.rx2;
			Des.ry2 = Src.ry2;
			Des.BodyWid = Src.BodyWid;
			Des.CPCJoint = Src.CPCJoint.Clone();
		}

		public static void SideDataCopy(DataArray.SideBase Des, DataArray.SideBase Src)
		{

			Des.ObjectType = Src.ObjectType;
			Des.Num = Src.Num;
			Des.AxisName = Src.AxisName;
			Des.DivideType = Src.DivideType;
			Des.Divide = Src.Divide;
			Des.Wideth = Src.Wideth;
			Des.SideType = Src.SideType;
			Des.p1 = Src.p1;
			Des.p2 = Src.p2;
			Des.SidePos = Src.SidePos;
			Des.SidePosition = Src.SidePosition;
			Des.UseTeityakuType = Src.UseTeityakuType;
			for (int uwa = 0; uwa < 2; uwa++)
			{
				for (int pri = 0; pri < 2; pri++)
				{
					Des.Teityaku[uwa].Order[pri].type = Src.Teityaku[uwa].Order[pri].type;
					Des.Teityaku[uwa].Order[pri].L1 = Src.Teityaku[uwa].Order[pri].L1;
					Des.Teityaku[uwa].Order[pri].L2 = Src.Teityaku[uwa].Order[pri].L2;
					Des.Teityaku[uwa].Order[pri].L3 = Src.Teityaku[uwa].Order[pri].L3;
					Des.Teityaku[uwa].Order[pri].Nige = Src.Teityaku[uwa].Order[pri].Nige;
					Des.Teityaku[uwa].Order[pri].La = Src.Teityaku[uwa].Order[pri].La;
					Des.Teityaku[uwa].Order[pri].NigeType = Src.Teityaku[uwa].Order[pri].NigeType;
				}
			}
			for (int uwa = 0; uwa < 2; uwa++)
			{
				for (int si = 0; si < 2; si++)
				{
					Des.Yotyou[uwa].Order[si].Lo_pos = Src.Yotyou[uwa].Order[si].Lo_pos;
					Des.Yotyou[uwa].Order[si].yotyou = Src.Yotyou[uwa].Order[si].yotyou;
					Des.Yotyou[uwa].Order[si].dPosition= Src.Yotyou[uwa].Order[si].dPosition;
				}
			}
			Des.Haunch.HaunchType = Src.Haunch.HaunchType;
			Des.Haunch.TrapezoidRange = Src.Haunch.TrapezoidRange;
			Des.StirrupUchinori.Enable = Src.StirrupUchinori.Enable;
			Des.StirrupUchinori.Uchinori = Src.StirrupUchinori.Uchinori;
		}


		public void DeleteData(int index)
		{
			Data.RemoveAt(index);
		}


		public bool CompareData(DataArray Des, DataArray Src)
		{
			if (Des.num != Src.num) return false;
			if (Des.BlockNum != Src.BlockNum) return false;
			if (Des.FlorName != Src.FlorName) return false;
			if (Des.ListName != Src.ListName) return false;
			if (Des.AxisName != Src.AxisName) return false;
			if (Des.Dir != Src.Dir) return false;
			if (Des.x1 != Src.x1) return false;
			if (Des.y1 != Src.y1) return false;
			if (Des.x2 != Src.x2) return false;
			if (Des.y2 != Src.y2) return false;
			if (Des.level != Src.level) return false;
			if (Des.length != Src.length) return false;
			if (Des.DivideType != Src.DivideType) return false;
			if (Des.Divide != Src.Divide) return false;
			if (Des.Uchinori != Src.Uchinori) return false;
			if (Des.Uchinori_Vertical != Src.Uchinori_Vertical) return false;
			if (Des.ConstructionSection != Src.ConstructionSection) return false;

			for (int sid = c.START; sid <= c.END; sid++)
			{

				if (Des.Side[sid].ObjectType != Src.Side[sid].ObjectType) return false;
				if (Des.Side[sid].Num != Src.Side[sid].Num) return false;
				if (Des.Side[sid].AxisName != Src.Side[sid].AxisName) return false;
				if (Des.Side[sid].DivideType != Src.Side[sid].DivideType) return false;
				if (Des.Side[sid].Divide != Src.Side[sid].Divide) return false;
				if (Des.Side[sid].Wideth != Src.Side[sid].Wideth) return false;
				if (Des.Side[sid].SideType != Src.Side[sid].SideType) return false;
				if (Des.Side[sid].p1 != Src.Side[sid].p1) return false;
				if (Des.Side[sid].p2 != Src.Side[sid].p2) return false;
				if (Des.Side[sid].SidePos != Src.Side[sid].SidePos) return false;
				if (Des.Side[sid].SidePosition != Src.Side[sid].SidePosition) return false;
				if (Des.Side[sid].Haunch.HaunchType != Src.Side[sid].Haunch.HaunchType) return false;
				if (Des.Side[sid].Haunch.HaunchType == HaunchTypes.Trapezoid)
				{
					if (Des.Side[sid].Haunch.TrapezoidRange != Src.Side[sid].Haunch.TrapezoidRange) return false;
				}
				if (Des.Side[sid].StirrupUchinori.Enable != Src.Side[sid].StirrupUchinori.Enable) return false;
				if (Des.Side[sid].StirrupUchinori.Enable)
				{
					if (Des.Side[sid].StirrupUchinori.Uchinori != Src.Side[sid].StirrupUchinori.Uchinori) return false;
				}

				if (Des.Side[sid].UseTeityakuType != Src.Side[sid].UseTeityakuType) return false;
				for (int uwa = 0; uwa < 2; uwa++)
				{
					for (int pri = 0; pri < 2; pri++)
					{
						if (Des.Side[sid].Teityaku[uwa].Order[pri].type != Src.Side[sid].Teityaku[uwa].Order[pri].type) return false;
						if (Des.Side[sid].Teityaku[uwa].Order[pri].L1 != Src.Side[sid].Teityaku[uwa].Order[pri].L1) return false;
						if (Des.Side[sid].Teityaku[uwa].Order[pri].L2 != Src.Side[sid].Teityaku[uwa].Order[pri].L2) return false;
						if (Des.Side[sid].Teityaku[uwa].Order[pri].L3 != Src.Side[sid].Teityaku[uwa].Order[pri].L3) return false;
						if (Des.Side[sid].Teityaku[uwa].Order[pri].La != Src.Side[sid].Teityaku[uwa].Order[pri].La) return false;
						if (Des.Side[sid].Teityaku[uwa].Order[pri].Nige != Src.Side[sid].Teityaku[uwa].Order[pri].Nige) return false;
						if (Des.Side[sid].Teityaku[uwa].Order[pri].NigeType != Src.Side[sid].Teityaku[uwa].Order[pri].NigeType) return false;
					}
				}
				for (int uwa = 0; uwa < 2; uwa++)
				{
					for (int si = 0; si < 2; si++)
					{
						if (Des.Side[sid].Yotyou[uwa].Order[si].Lo_pos != Src.Side[sid].Yotyou[uwa].Order[si].Lo_pos) return false;
						if (Des.Side[sid].Yotyou[uwa].Order[si].yotyou != Src.Side[sid].Yotyou[uwa].Order[si].yotyou) return false;
						if (Des.Side[sid].Yotyou[uwa].Order[si].dPosition!= Src.Side[sid].Yotyou[uwa].Order[si].dPosition) return false;
					}
				}
			}
			if (Des.Canty.Sentan.Nige != Src.Canty.Sentan.Nige) return false;
			for (int uwa = 0; uwa < 2; uwa++)
			{
				for (int pri = 0; pri < 2; pri++)
				{
					if (Des.Canty.Teityaku[uwa].Order[pri].type != Src.Canty.Teityaku[uwa].Order[pri].type) return false;
					if (Des.Canty.Teityaku[uwa].Order[pri].L1 != Src.Canty.Teityaku[uwa].Order[pri].L1) return false;
					if (Des.Canty.Teityaku[uwa].Order[pri].L2 != Src.Canty.Teityaku[uwa].Order[pri].L2) return false;
					if (Des.Canty.Teityaku[uwa].Order[pri].L3 != Src.Canty.Teityaku[uwa].Order[pri].L3) return false;
					if (Des.Canty.Teityaku[uwa].Order[pri].La != Src.Canty.Teityaku[uwa].Order[pri].La) return false;
					if (Des.Canty.Teityaku[uwa].Order[pri].Nige != Src.Canty.Teityaku[uwa].Order[pri].Nige) return false;
					if (Des.Canty.Teityaku[uwa].Order[pri].NigeType != Src.Canty.Teityaku[uwa].Order[pri].NigeType) return false;
				}
			}
			if (Des.Canty.Yotyou.Lo_pos != Src.Canty.Yotyou.Lo_pos) return false;
			if (Des.Canty.Yotyou.yotyou != Src.Canty.Yotyou.yotyou) return false;

			if (Des.Utitugi.Oldversion.Exist != Src.Utitugi.Oldversion.Exist) return false;
			if (Des.Utitugi.Oldversion.JointLength != Src.Utitugi.Oldversion.JointLength) return false;
			if (Des.Utitugi.Oldversion.Taiatsu != Src.Utitugi.Oldversion.Taiatsu) return false;
			if (Des.Utitugi.UtitugiMode != Src.Utitugi.UtitugiMode) return false;
			for (int i = 0; i < 3; i++)
			{
				if (Des.Utitugi.Side[i].Dansu != Src.Utitugi.Side[i].Dansu) return false;
				if (Des.Utitugi.Side[i].Distance != Src.Utitugi.Side[i].Distance) return false;
				if (Des.Utitugi.Side[i].JointLength != Src.Utitugi.Side[i].JointLength) return false;
				for (int j = 0; j < Des.Utitugi.Side[i].Dansu; j++)
				{
					if (Des.Utitugi.Side[i].PositionH[j] != Src.Utitugi.Side[i].PositionH[j]) return false;
				}
			}

			if (Des.Kaburi.Wid.type != Src.Kaburi.Wid.type) return false;
			if (Des.Kaburi.Wid.b != Src.Kaburi.Wid.b) return false;
			if (Des.Kaburi.Hight.type != Src.Kaburi.Hight.type) return false;
			if (Des.Kaburi.Hight.b != Src.Kaburi.Hight.b) return false;

			for (int i = 0; i < 3; i++)
			{
				if (Des.DaboName[i] != Src.DaboName[i]) return false;
				if (Des.DaboTsuriageName[i] != Src.DaboTsuriageName[i]) return false;
				if (Des.DaboHabadomeName[i] != Src.DaboHabadomeName[i]) return false;
			}

			if (Des.CouplerType != Src.CouplerType) return false;

			if (Des.AngleType != Src.AngleType) return false;
			if (Des.AngleType_Vertical != Src.AngleType_Vertical) return false;

			if (Des.AngleType_Vertical == AngleTypes.SlantAngle)
			{
				for (int sid = c.START; sid <= c.END; sid++)
				{
					if (Des.Vertical_Level[sid] != Src.Vertical_Level[sid]) return false;
				}
			}

			if (Des.AngleType == AngleTypes.SlantAngle)
			{
				if (Des.OrderDirection != Src.OrderDirection) return false;
				if (Des.rx1 != Src.rx1) return false;
				if (Des.ry1 != Src.ry1) return false;
				if (Des.rx2 != Src.rx2) return false;
				if (Des.ry2 != Src.ry2) return false;
				if (Des.BodyWid != Src.BodyWid) return false;
				for (int sid = c.START; sid <= c.END; sid++)
				{
					if (Des.SlantSide[sid].rx1 != Src.SlantSide[sid].rx1) return false;
					if (Des.SlantSide[sid].ry1 != Src.SlantSide[sid].ry1) return false;
					if (Des.SlantSide[sid].rx2 != Src.SlantSide[sid].rx2) return false;
					if (Des.SlantSide[sid].ry2 != Src.SlantSide[sid].ry2) return false;
					if (Des.SlantSide[sid].wid != Src.SlantSide[sid].wid) return false;
					if (Des.SlantSide[sid].bIsCantilever != Src.SlantSide[sid].bIsCantilever) return false;
					if (Des.SlantSide[sid].CoreDivideType != Src.SlantSide[sid].CoreDivideType) return false;
				}
			}

			if (Des.CPCJoint.Center.AlignType != Src.CPCJoint.Center.AlignType) return false;
			if (Des.CPCJoint.Center.CPCJoint.PosType != Src.CPCJoint.Center.CPCJoint.PosType) return false;
			if (Des.CPCJoint.Center.CPCJoint.position != Src.CPCJoint.Center.CPCJoint.position) return false;
			if (Des.CPCJoint.EndPilJoint != Src.CPCJoint.EndPilJoint) return false;
			for (var side = 0; side < 2; side++)
			{
				if (Des.CPCJoint.Side[side].PosType != Src.CPCJoint.Side[side].PosType) return false;
				if (Des.CPCJoint.Side[side].position != Src.CPCJoint.Side[side].position) return false;
			}
			if (Des.CPCJoint.SpanPCType != Src.CPCJoint.SpanPCType) return false;

			return true;
		}



		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データの読み込み
		/// </summary>
		/// <param name="Filename">ファイルのパス</param>
		/// <returns>結果</returns>
		public bool DataRead(string Filename)
		{
			DataReadWrite.DataRead DR = new DataReadWrite.DataRead();

			Data.Clear();
			
			if(DR.Open(Filename)==false) return false;

			string name,str;
			int num; float fnum;
			int index = 0, div = 0, us = 0, od = 0, sid = 0, h = 0;

			while (DR.dRead(out name, out str, out num, out fnum))
			{
				if (name == "GirBodyMax")
				{
					for (int i = 0; i < num; i++) AddNewDataArray();
				}
				if (name == "No.") index = num;
				if (name == "Num") Data[index].num = num;
				if (name == "ParentBlockNum") Data[index].BlockNum = num;
				if (name == "FlorName") Data[index].FlorName = str;
				if (name == "Dir") Data[index].Dir = num;
				if (name == "ListName") Data[index].ListName = str;
				if (name == "MainAxisName") Data[index].AxisName = str;
				if (name == "MainDivideType") Data[index].DivideType = num;
				if (name == "MainDivide") Data[index].Divide = num;
				if (name == "Level") Data[index].level = num;
				if (name == "Length") Data[index].length = num;
				if (name == "x1") Data[index].x1 = num;
				if (name == "x2") Data[index].x2 = num;
				if (name == "y1") Data[index].y1 = num;
				if (name == "y2") Data[index].y2 = num;

				if (name == "KaburiWidType") Data[index].Kaburi.Wid.type = num;
				if (name == "KaburiWidB") Data[index].Kaburi.Wid.b = num;
				if (name == "KaburiHightType") Data[index].Kaburi.Hight.type = num;
				if (name == "KaburiHightB") Data[index].Kaburi.Hight.b = num;
				if (name == "KaburiHightLow") Data[index].Kaburi.Hight.Low = num;

				if (name == "ConstructionSection") Data[index].ConstructionSection = num;

				if (name == "Div") div = num;
				if (name == "ObjectType") Data[index].Side[div].ObjectType = (ObjectTypes)num;
				if (name == "SideNum") Data[index].Side[div].Num = num;
				if (name == "SideType") Data[index].Side[div].SideType = num;
				if (name == "Width") Data[index].Side[div].Wideth = num;
				if (name == "SideAxisName") Data[index].Side[div].AxisName = str;
				if (name == "SideDivideType") Data[index].Side[div].DivideType = num;
				if (name == "SideDivide") Data[index].Side[div].Divide = num;
				if (name == "SideP1") Data[index].Side[div].p1 = num;
				if (name == "SideP2") Data[index].Side[div].p2 = num;

				if (name == "SidePos") Data[index].Side[div].SidePos = (SidePosTypes)num;
				if (name == "SidePosition") Data[index].Side[div].SidePosition = num;

				if (name == "SideUseTeityakuType") Data[index].Side[div].UseTeityakuType = (ListUseTeityakuTypes)num;

				if (name == "UwaShita") us = num;
				if (name == "Order") od = num;
				if (name == "TeityakuType") Data[index].Side[div].Teityaku[us].Order[od].type = num;
				if (name == "TeityakuL1") Data[index].Side[div].Teityaku[us].Order[od].L1 = num;
				if (name == "TeityakuL2") Data[index].Side[div].Teityaku[us].Order[od].L2 = num;
				if (name == "TeityakuL3") Data[index].Side[div].Teityaku[us].Order[od].L3 = num;
				if (name == "TeityakuLa") Data[index].Side[div].Teityaku[us].Order[od].La = num;
				if (name == "TeityakuNige") Data[index].Side[div].Teityaku[us].Order[od].Nige = num;
				if (name == "TeityakuNigeType") Data[index].Side[div].Teityaku[us].Order[od].NigeType = (TeityakuNigeTypes)num;
				if (name == "YotyouLoPos") Data[index].Side[div].Yotyou[us].Order[od].Lo_pos = (GirderPosTypes)num;
				if (name == "Yotyou_dPos") Data[index].Side[div].Yotyou[us].Order[od].dPosition = fnum;
				if (name == "YotyouLen") Data[index].Side[div].Yotyou[us].Order[od].yotyou = num;

				if (name == "StirrupUchinoriEnable") Data[index].Side[div].StirrupUchinori.Enable = num != 0;
				if (name == "StirrupUchinoriRange") Data[index].Side[div].StirrupUchinori.Uchinori = num;

				if (name == "CantyTeiUwaPriType") Data[index].Canty.Teityaku[c.UWA].Order[c.PRI].type = num;
				if (name == "CantyTeiUwaPriL1") Data[index].Canty.Teityaku[c.UWA].Order[c.PRI].L1 = num;
				if (name == "CantyTeiUwaPriL2") Data[index].Canty.Teityaku[c.UWA].Order[c.PRI].L2 = num;
				if (name == "CantyTeiUwaPriL3") Data[index].Canty.Teityaku[c.UWA].Order[c.PRI].L3 = num;
				if (name == "CantyTeiUwaPriLa") Data[index].Canty.Teityaku[c.UWA].Order[c.PRI].La = num;
				if (name == "CantyTeiUwaPriNige") Data[index].Canty.Teityaku[c.UWA].Order[c.PRI].Nige = num;
				if (name == "CantyTeiUwaPriNigeType") Data[index].Canty.Teityaku[c.UWA].Order[c.PRI].NigeType = (TeityakuNigeTypes)num;
				if (name == "CantyTeiUwaSecType") Data[index].Canty.Teityaku[c.UWA].Order[c.SEC].type = num;
				if (name == "CantyTeiUwaSecL1") Data[index].Canty.Teityaku[c.UWA].Order[c.SEC].L1 = num;
				if (name == "CantyTeiUwaSecL2") Data[index].Canty.Teityaku[c.UWA].Order[c.SEC].L2 = num;
				if (name == "CantyTeiUwaSecL3") Data[index].Canty.Teityaku[c.UWA].Order[c.SEC].L3 = num;
				if (name == "CantyTeiUwaSecLa") Data[index].Canty.Teityaku[c.UWA].Order[c.SEC].La = num;
				if (name == "CantyTeiUwaSecNige") Data[index].Canty.Teityaku[c.UWA].Order[c.SEC].Nige = num;
				if (name == "CantyTeiUwaSecNigeType") Data[index].Canty.Teityaku[c.UWA].Order[c.SEC].NigeType = (TeityakuNigeTypes)num;
				if (name == "CantyTeiShitaPriType") Data[index].Canty.Teityaku[c.SHITA].Order[c.PRI].type = num;
				if (name == "CantyTeiShitaPriL1") Data[index].Canty.Teityaku[c.SHITA].Order[c.PRI].L1 = num;
				if (name == "CantyTeiShitaPriL2") Data[index].Canty.Teityaku[c.SHITA].Order[c.PRI].L2 = num;
				if (name == "CantyTeiShitaPriL3") Data[index].Canty.Teityaku[c.SHITA].Order[c.PRI].L3 = num;
				if (name == "CantyTeiShitaPriLa") Data[index].Canty.Teityaku[c.SHITA].Order[c.PRI].La = num;
				if (name == "CantyTeiShitaPriNige") Data[index].Canty.Teityaku[c.SHITA].Order[c.PRI].Nige = num;
				if (name == "CantyTeiShitaPriNigeType") Data[index].Canty.Teityaku[c.SHITA].Order[c.PRI].NigeType = (TeityakuNigeTypes)num;
				if (name == "CantyTeiShitaSecType") Data[index].Canty.Teityaku[c.SHITA].Order[c.SEC].type = num;
				if (name == "CantyTeiShitaSecL1") Data[index].Canty.Teityaku[c.SHITA].Order[c.SEC].L1 = num;
				if (name == "CantyTeiShitaSecL2") Data[index].Canty.Teityaku[c.SHITA].Order[c.SEC].L2 = num;
				if (name == "CantyTeiShitaSecL3") Data[index].Canty.Teityaku[c.SHITA].Order[c.SEC].L3 = num;
				if (name == "CantyTeiShitaSecLa") Data[index].Canty.Teityaku[c.SHITA].Order[c.SEC].La = num;
				if (name == "CantyTeiShitaSecNige") Data[index].Canty.Teityaku[c.SHITA].Order[c.SEC].Nige = num;
				if (name == "CantyTeiShitaSecNigeType") Data[index].Canty.Teityaku[c.SHITA].Order[c.SEC].NigeType = (TeityakuNigeTypes)num;

				if (name == "CantyYotyouLoPos") Data[index].Canty.Yotyou.Lo_pos = (CantyPosTypes)num;
				if (name == "CantyYotyouLen") Data[index].Canty.Yotyou.yotyou = num;
				if (name == "CantySentanNige") Data[index].Canty.Sentan.Nige = num;

				if (name == "HaunchType") Data[index].Side[div].Haunch.HaunchType = (HaunchTypes)num;
				if (name == "HaunchTrapezoidRange") Data[index].Side[div].Haunch.TrapezoidRange = num;

				if (name == "SlantSideRx1") Data[index].SlantSide[div].rx1 = num;
				if (name == "SlantSideRy1") Data[index].SlantSide[div].ry1 = num;
				if (name == "SlantSideRx2") Data[index].SlantSide[div].rx2 = num;
				if (name == "SlantSideRy2") Data[index].SlantSide[div].ry2 = num;
				if (name == "SlantSideWidth") Data[index].SlantSide[div].wid = num;
				if (name == "SlantSideIsCantilever") Data[index].SlantSide[div].bIsCantilever = num != 0;
				if (name == "SlantSideCoreDivideType") Data[index].SlantSide[div].CoreDivideType = num;

				if (name == "StrMeshuExist") Data[index].Utitugi.Oldversion.Exist = num > 0 ? true : false; //旧
				if (name == "StrMeshuJointLenght") Data[index].Utitugi.Oldversion.JointLength = num; //旧
				if (name == "strMeshuTaiatsu") Data[index].Utitugi.Oldversion.Taiatsu = num; //旧
				
				if (name == "StrUtitugiExist") Data[index].Utitugi.Oldversion.Exist = num > 0 ? true : false;
				if (name == "StrUtitugiJointLenght") Data[index].Utitugi.Oldversion.JointLength = num;
				if (name == "StrUtitugiTaiatsu") Data[index].Utitugi.Oldversion.Taiatsu = num;

				if (name == "StrUtitugiMode") Data[index].Utitugi.UtitugiMode = (GirBodyUtitugis)num;
				if (name == "StrUtitugi_Side") sid = num;
				if (name == "StrUtitugi_Dansu") Data[index].Utitugi.Side[sid].Dansu = num;
				if (name == "StrUtitugi_Distance") Data[index].Utitugi.Side[sid].Distance = num;
				if (name == "StrUtitugi_JointLength") Data[index].Utitugi.Side[sid].JointLength = num;
				if (name == "StrUtitugi_PositionCount") h = num;
				if (name == "StrUtitugi_PositionH") Data[index].Utitugi.Side[sid].PositionH[h] = num;

				if (name == "DaboNameStart") Data[index].DaboName[0] = str;
				if (name == "DaboNameCenter") Data[index].DaboName[2] = str;
				if (name == "DaboNameEnd") Data[index].DaboName[1] = str;

				if (name == "DaboNameStart_Truriage") Data[index].DaboTsuriageName[0] = str;
				if (name == "DaboNameCenter_Truriage") Data[index].DaboTsuriageName[2] = str;
				if (name == "DaboNameEnd_Truriage") Data[index].DaboTsuriageName[1] = str;

				if (name == "DaboNameStart_Habadome") Data[index].DaboHabadomeName[0] = str;
				if (name == "DaboNameCenter_Habadome") Data[index].DaboHabadomeName[2] = str;
				if (name == "DaboNameEnd_Habadome") Data[index].DaboHabadomeName[1] = str;

				if (name == "CouplerType") Data[index].CouplerType = (CouplerType)num;

				if (name == "AngleType") Data[index].AngleType = (AngleTypes)num;
				if (name == "AngleType_Vertical") Data[index].AngleType_Vertical = (AngleTypes)num;
				if (name == "OrderDirection") Data[index].OrderDirection = (OrderDirections)num;

				if (name == "rx1") Data[index].rx1 = num;
				if (name == "ry1") Data[index].ry1 = num;
				if (name == "rx2") Data[index].rx2 = num;
				if (name == "ry2") Data[index].ry2 = num;

				if (name == "Uchinori") Data[index].Uchinori = num;
				if (name == "Uchinori_Vertical") Data[index].Uchinori_Vertical = num;

				if (name == "VerticalLevel_Start") Data[index].Vertical_Level[c.START] = num;
				if (name == "VerticalLevel_End") Data[index].Vertical_Level[c.END] = num;


				if (name == "BodyWid") Data[index].BodyWid = num;

				if (name == "PC_SpanPCType") Data[index].CPCJoint.SpanPCType = (SpanPCTypes)num;
				if (name == "PC_EndPilJoint") Data[index].CPCJoint.EndPilJoint = (EndPilJoints)num;
				if (name == "PC_Start_PosType") Data[index].CPCJoint.Side[c.START].PosType = (PCJoint.PosTypes)num;
				if (name == "PC_Start_position") Data[index].CPCJoint.Side[c.START].position = num;
				if (name == "PC_End_PosType") Data[index].CPCJoint.Side[c.END].PosType = (PCJoint.PosTypes)num;
				if (name == "PC_End_position") Data[index].CPCJoint.Side[c.END].position = num;
				if (name == "PC_Center_AlignType") Data[index].CPCJoint.Center.AlignType = (PCJointCenter.AlignTypes)num;
				if (name == "PC_Center_PosType") Data[index].CPCJoint.Center.CPCJoint.PosType = (PCJoint.PosTypes)num;
				if (name == "PC_Center_position") Data[index].CPCJoint.Center.CPCJoint.position = num;
			}

			DR.Close();
			return true;
		}
		
		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// データの聞き込み
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool DataWrite(string Filename)
		{
			DataReadWrite.DataWrite DW = new DataReadWrite.DataWrite();
			if (DW.Open(Filename) == false) return false;

			int max=0;
			for (int i = 0; i < DataMax; i++) if (Data[i].BlockNum > 0) max++;
			DW.dString("::GirBody format Version 1.00::");
			DW.dEnter();
			DW.dWrite("GirBodyMax", max, 5);
			DW.dEnter();
			for (int i = 0, count = 0; i < DataMax; i++)
			{
				if (Data[i].BlockNum <= 0) continue;
				DW.dString("+++");
				DW.dWrite("No.", count, 5);
				DW.dWrite("Num", Data[i].num, 5);
				DW.dWrite("ParentBlockNum", Data[i].BlockNum, 5);
				DW.dWrite("FlorName", Data[i].FlorName, 10);
				DW.dWrite("Dir", Data[i].Dir, 3);
				DW.dWrite("ListName", Data[i].ListName, 10);
				DW.dEnter(); DW.dString(" ");
				DW.dWrite("MainAxisName", Data[i].AxisName, 10);
				DW.dWrite("MainDivideType", Data[i].DivideType, 3);
				DW.dWrite("MainDivide", Data[i].Divide, 5);
				DW.dEnter(); DW.dString(" ");
				DW.dWrite("Level", Data[i].level, 5);
				DW.dWrite("Length", Data[i].length, 5);
				DW.dEnter(); DW.dString(" ");
				DW.dWrite("x1", Data[i].x1, 10);
				DW.dWrite("x2", Data[i].x2, 10);
				DW.dWrite("y1", Data[i].y1, 10);
				DW.dWrite("y2", Data[i].y2, 10);
				DW.dEnter();
				DW.dWrite("KaburiWidType", Data[i].Kaburi.Wid.type, 3);
				DW.dWrite("KaburiWidB", Data[i].Kaburi.Wid.b, 5);
				DW.dWrite("KaburiHightType", Data[i].Kaburi.Hight.type, 3);
				DW.dWrite("KaburiHightB", Data[i].Kaburi.Hight.b, 5);
				DW.dWrite("KaburiHightLow", Data[i].Kaburi.Hight.Low, 5);
				DW.dEnter();
				DW.dWrite("ConstructionSection", Data[i].ConstructionSection, 3);
				DW.dEnter();

				for (int div = 0; div < 2; div++)
				{
					DW.dString(" ---");
					DW.dWrite("Div", div, 3);
					DW.dEnter(); DW.dString("  ");
					DW.dWrite("ObjectType", (int)Data[i].Side[div].ObjectType, 3);
					DW.dWrite("SideNum", Data[i].Side[div].Num, 5);
					DW.dWrite("SideType", Data[i].Side[div].SideType, 3);
					DW.dWrite("Width", Data[i].Side[div].Wideth, 5);
					DW.dEnter(); DW.dString("  ");
					DW.dWrite("SideAxisName", Data[i].Side[div].AxisName, 10);
					DW.dWrite("SideDivideType", Data[i].Side[div].DivideType, 3);
					DW.dWrite("SideDivide", Data[i].Side[div].Divide, 5);
					DW.dWrite("SideP1", Data[i].Side[div].p1, 10);
					DW.dWrite("SideP2", Data[i].Side[div].p2, 10);
					DW.dEnter(); DW.dString("  ");

					DW.dWrite("SidePos", (int)Data[i].Side[div].SidePos, 3);
					DW.dWrite("SidePosition", Data[i].Side[div].SidePosition, 3);
					DW.dEnter();

					DW.dWrite("SideUseTeityakuType", (int)Data[i].Side[div].UseTeityakuType, 3);
					DW.dEnter();

					for (int us = 0; us < 2; us++)
					{ //c.UWA,c.SHITA
						DW.dString("  ");
						DW.dWrite("UwaShita", us, 2); DW.dEnter();
						for (int od = 0; od < 2; od++)
						{ //c.PRI,c.SEC 
							DW.dString("   ");
							DW.dWrite("Order", od, 2);
							DW.dWrite("TeityakuType", Data[i].Side[div].Teityaku[us].Order[od].type, 3);
							DW.dWrite("TeityakuL1", Data[i].Side[div].Teityaku[us].Order[od].L1, 3);
							DW.dWrite("TeityakuL2", Data[i].Side[div].Teityaku[us].Order[od].L2, 3);
							DW.dWrite("TeityakuL3", Data[i].Side[div].Teityaku[us].Order[od].L3, 3);
							DW.dWrite("TeityakuLa", Data[i].Side[div].Teityaku[us].Order[od].La, 3);
							DW.dWrite("TeityakuNige", Data[i].Side[div].Teityaku[us].Order[od].Nige, 3);
							DW.dWrite("TeityakuNigeType", (int)Data[i].Side[div].Teityaku[us].Order[od].NigeType, 3);
							DW.dEnter();
						}
						for (int od = 0; od < 2; od++)
						{ //Side,Center 
							DW.dString("   ");
							DW.dWrite("Order", od, 2);
							DW.dWrite("YotyouLoPos", (int)Data[i].Side[div].Yotyou[us].Order[od].Lo_pos, 3);
							DW.dWrite("Yotyou_dPos", Data[i].Side[div].Yotyou[us].Order[od].dPosition, 3);
							DW.dWrite("YotyouLen", Data[i].Side[div].Yotyou[us].Order[od].yotyou, 3);
							DW.dEnter();
						}
					}
					DW.dString("   ");
					DW.dWrite("HaunchType", (int)Data[i].Side[div].Haunch.HaunchType, 3);
					DW.dWrite("HaunchTrapezoidRange", Data[i].Side[div].Haunch.TrapezoidRange, 5);
					DW.dEnter();

					DW.dString("   ");
					DW.dWrite("StirrupUchinoriEnable", Data[i].Side[div].StirrupUchinori.Enable, 3);
					DW.dWrite("StirrupUchinoriRange", Data[i].Side[div].StirrupUchinori.Uchinori, 5);
					DW.dEnter();

					DW.dWrite("SlantSideRx1", Data[i].SlantSide[div].rx1, 5);
					DW.dWrite("SlantSideRy1", Data[i].SlantSide[div].ry1, 5);
					DW.dWrite("SlantSideRx2", Data[i].SlantSide[div].rx2, 5);
					DW.dWrite("SlantSideRy2", Data[i].SlantSide[div].ry2, 5);
					DW.dWrite("SlantSideWidth", Data[i].SlantSide[div].wid, 5);
					DW.dWrite("SlantSideIsCantilever", Data[i].SlantSide[div].bIsCantilever, 3);
					DW.dWrite("SlantSideCoreDivideType", Data[i].SlantSide[div].CoreDivideType, 3);
					DW.dEnter();
				}
				DW.dString(" ---Canty"); DW.dEnter(); DW.dString("  ");

				DW.dWrite("CantyTeiUwaPriType", Data[i].Canty.Teityaku[c.UWA].Order[c.PRI].type, 5);
				DW.dWrite("CantyTeiUwaPriL1", Data[i].Canty.Teityaku[c.UWA].Order[c.PRI].L1, 5);
				DW.dWrite("CantyTeiUwaPriL2", Data[i].Canty.Teityaku[c.UWA].Order[c.PRI].L2, 5);
				DW.dWrite("CantyTeiUwaPriL3", Data[i].Canty.Teityaku[c.UWA].Order[c.PRI].L3, 5);
				DW.dWrite("CantyTeiUwaPriLa", Data[i].Canty.Teityaku[c.UWA].Order[c.PRI].La, 5);
				DW.dWrite("CantyTeiUwaPriNige", Data[i].Canty.Teityaku[c.UWA].Order[c.PRI].Nige, 5);
				DW.dWrite("CantyTeiUwaPriNigeType", (int)Data[i].Canty.Teityaku[c.UWA].Order[c.PRI].NigeType, 5);
				DW.dEnter(); DW.dString("  ");
				DW.dWrite("CantyTeiUwaSecType", Data[i].Canty.Teityaku[c.UWA].Order[c.SEC].type, 5);
				DW.dWrite("CantyTeiUwaSecL1", Data[i].Canty.Teityaku[c.UWA].Order[c.SEC].L1, 5);
				DW.dWrite("CantyTeiUwaSecL2", Data[i].Canty.Teityaku[c.UWA].Order[c.SEC].L2, 5);
				DW.dWrite("CantyTeiUwaSecL3", Data[i].Canty.Teityaku[c.UWA].Order[c.SEC].L3, 5);
				DW.dWrite("CantyTeiUwaSecLa", Data[i].Canty.Teityaku[c.UWA].Order[c.SEC].La, 5);
				DW.dWrite("CantyTeiUwaSecNige", Data[i].Canty.Teityaku[c.UWA].Order[c.SEC].Nige, 5);
				DW.dWrite("CantyTeiUwaSecNigeType", (int)Data[i].Canty.Teityaku[c.UWA].Order[c.SEC].NigeType, 5);
				DW.dEnter(); DW.dString("  ");
				DW.dWrite("CantyTeiShitaPriType", Data[i].Canty.Teityaku[c.SHITA].Order[c.PRI].type, 5);
				DW.dWrite("CantyTeiShitaPriL1", Data[i].Canty.Teityaku[c.SHITA].Order[c.PRI].L1, 5);
				DW.dWrite("CantyTeiShitaPriL2", Data[i].Canty.Teityaku[c.SHITA].Order[c.PRI].L2, 5);
				DW.dWrite("CantyTeiShitaPriL3", Data[i].Canty.Teityaku[c.SHITA].Order[c.PRI].L3, 5);
				DW.dWrite("CantyTeiShitaPriLa", Data[i].Canty.Teityaku[c.SHITA].Order[c.PRI].La, 5);
				DW.dWrite("CantyTeiShitaPriNige", Data[i].Canty.Teityaku[c.SHITA].Order[c.PRI].Nige, 5);
				DW.dWrite("CantyTeiShitaPriNigeType", (int)Data[i].Canty.Teityaku[c.SHITA].Order[c.PRI].NigeType, 5);
				DW.dEnter(); DW.dString("  ");
				DW.dWrite("CantyTeiShitaSecType", Data[i].Canty.Teityaku[c.SHITA].Order[c.SEC].type, 5);
				DW.dWrite("CantyTeiShitaSecL1", Data[i].Canty.Teityaku[c.SHITA].Order[c.SEC].L1, 5);
				DW.dWrite("CantyTeiShitaSecL2", Data[i].Canty.Teityaku[c.SHITA].Order[c.SEC].L2, 5);
				DW.dWrite("CantyTeiShitaSecL3", Data[i].Canty.Teityaku[c.SHITA].Order[c.SEC].L3, 5);
				DW.dWrite("CantyTeiShitaSecLa", Data[i].Canty.Teityaku[c.SHITA].Order[c.SEC].La, 5);
				DW.dWrite("CantyTeiShitaSecNige", Data[i].Canty.Teityaku[c.SHITA].Order[c.SEC].Nige, 5);
				DW.dWrite("CantyTeiShitaSecNigeType", (int)Data[i].Canty.Teityaku[c.SHITA].Order[c.SEC].NigeType, 5);
				DW.dEnter(); DW.dString("  ");

				DW.dWrite("CantyYotyouLoPos", (int)Data[i].Canty.Yotyou.Lo_pos, 3);
				DW.dWrite("CantyYotyouLen", Data[i].Canty.Yotyou.yotyou, 3);
				DW.dWrite("CantySentanNige", Data[i].Canty.Sentan.Nige, 3);
				DW.dEnter();
				
				DW.dString(" ---StrUtitugi"); DW.dEnter(); DW.dString("  ");
				DW.dWrite("StrUtitugiExist", Data[i].Utitugi.Oldversion.Exist ? 1 : 0, 5);
				DW.dWrite("StrUtitugiJointLenght", Data[i].Utitugi.Oldversion.JointLength, 5);
				DW.dWrite("StrUtitugiTaiatsu", Data[i].Utitugi.Oldversion.Taiatsu, 5);
				DW.dEnter();

				DW.dWrite("StrUtitugiMode", (int)Data[i].Utitugi.UtitugiMode, 5);
				DW.dEnter();
				for (int sid = 0; sid < 3; sid++)
				{
					DW.dWrite("StrUtitugi_Side", sid, 5);
					DW.dWrite("StrUtitugi_Dansu", Data[i].Utitugi.Side[sid].Dansu, 5);
					DW.dWrite("StrUtitugi_Distance", Data[i].Utitugi.Side[sid].Distance, 5);
					DW.dWrite("StrUtitugi_JointLength", Data[i].Utitugi.Side[sid].JointLength, 5);
					DW.dEnter();
					for (int h = 0; h < 3; h++)
					{
						DW.dWrite("StrUtitugi_PositionCount", h, 5);
						DW.dWrite("StrUtitugi_PositionH", Data[i].Utitugi.Side[sid].PositionH[h], 5);
						DW.dEnter();
					}
				}

				DW.dString(" ---DaboName\n");
				DW.dWrite("DaboNameStart", Data[i].DaboName[0], 10);
				DW.dWrite("DaboNameCenter", Data[i].DaboName[2], 10);
				DW.dWrite("DaboNameEnd", Data[i].DaboName[1], 10);
				DW.dEnter();

				DW.dWrite("DaboNameStart_Truriage", Data[i].DaboTsuriageName[0], 10);
				DW.dWrite("DaboNameCenter_Truriage", Data[i].DaboTsuriageName[2], 10);
				DW.dWrite("DaboNameEnd_Truriage", Data[i].DaboTsuriageName[1], 10);
				DW.dEnter();

				DW.dWrite("DaboNameStart_Habadome", Data[i].DaboHabadomeName[0], 10);
				DW.dWrite("DaboNameCenter_Habadome", Data[i].DaboHabadomeName[2], 10);
				DW.dWrite("DaboNameEnd_Habadome", Data[i].DaboHabadomeName[1], 10);
				DW.dEnter();

				DW.dWrite("CouplerType", (int)Data[i].CouplerType, 5);
				DW.dEnter();

				DW.dWrite("AngleType", (int)Data[i].AngleType, 3);
				DW.dWrite("AngleType_Vertical", (int)Data[i].AngleType_Vertical, 3);
				DW.dWrite("OrderDirection", (int)Data[i].OrderDirection, 3);
				DW.dEnter();

				DW.dWrite("rx1", Data[i].rx1, 5);
				DW.dWrite("ry1", Data[i].ry1, 5);
				DW.dWrite("rx2", Data[i].rx2, 5);
				DW.dWrite("ry2", Data[i].ry2, 5);
				DW.dEnter();

				DW.dWrite("Uchinori", Data[i].Uchinori, 5);
				DW.dWrite("Uchinori_Vertical", Data[i].Uchinori_Vertical, 5);
				DW.dEnter();

				DW.dWrite("VerticalLevel_Start", Data[i].Vertical_Level[c.START], 5);
				DW.dWrite("VerticalLevel_End", Data[i].Vertical_Level[c.END], 5);
				DW.dEnter();

				DW.dWrite("BodyWid", Data[i].BodyWid, 5);
				DW.dEnter();

				DW.dWrite("PC_SpanPCType", (int)Data[i].CPCJoint.SpanPCType, 5);
				DW.dWrite("PC_EndPilJoint", (int)Data[i].CPCJoint.EndPilJoint, 5);
				DW.dEnter();
				DW.dWrite("PC_Start_PosType", (int)Data[i].CPCJoint.Side[c.START].PosType, 5);
				DW.dWrite("PC_Start_position", Data[i].CPCJoint.Side[c.START].position, 5);
				DW.dWrite("PC_End_PosType", (int)Data[i].CPCJoint.Side[c.END].PosType, 5);
				DW.dWrite("PC_End_position", Data[i].CPCJoint.Side[c.END].position, 5);
				DW.dEnter();
				DW.dWrite("PC_Center_AlignType", (int)Data[i].CPCJoint.Center.AlignType, 5);
				DW.dWrite("PC_Center_PosType", (int)Data[i].CPCJoint.Center.CPCJoint.PosType, 5);
				DW.dWrite("PC_Center_position", Data[i].CPCJoint.Center.CPCJoint.position, 5);
				DW.dEnter();


				count++;
			}
 

			DW.Close();
			return true;
		}

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// スパンのインデックスを得る
		/// </summary>
		/// <param name="num">スパン番号</param>
		/// <returns>インデックス</returns>
		public int GetGirBodyIndex(int num)
		{
			for (int i = 0; i < DataMax; i++)
			{
				if (Data[i].num == num) return i;
			}
			return -1;
		}

		public DataArray GetGirBody(int ID)
		{
			var index = GetGirBodyIndex(ID);
			if (index != -1)
			{
				var span = Data[index];
				return span;
			}
			return null;
		}

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 躯体の振り分けをセットする
		/// </summary>
		/// <param name="num">スパンインデックス</param>
		/// <param name="CAxis"></param>
		/// <param name="CGirList"></param>
		/// <param name="CFlor"></param>
		/// <param name="FlorName"></param>
		public void SetDivide(int num, Axis CAxis,GirList CGirList,Flor CFlor,string FlorName)
		{
			int AxisIndex,ListIndex;
			int Dir, rDir;
			int divide_type, divide;
			int axis_pos,ax_line;
			int x1, y1, x2, y2;
			int p1, p2;
			int wid;

			Dir = -1; axis_pos=0; wid = 0;
			AxisIndex = 0; ListIndex = 0; ax_line = 0;

			AxisIndex = CAxis.GetAxisIndex(FlorName, CFlor);
			ListIndex = CGirList.GetListIndex(FlorName, Data[num].ListName, CFlor);
			wid = CGirList[ListIndex].GetBodyWid();

			if (wid == -1)
			{
				string mess = "以下のリストの躯体幅を得ることができませんでした。" + Environment.NewLine;
				mess += CGirList[ListIndex].flor + "階 " + CGirList[ListIndex].name;
				throw new ApplicationException(mess);
			}

			Dir = Data[num].Dir;
			if (Dir == c.X) rDir = c.Y; else rDir = c.X;
			ax_line = CAxis.GetAxisLineIndex(AxisIndex, rDir, Data[num].AxisName);
			if (ax_line == -1)
			{
				string Mess = String.Format("軸名称 {0} が見つかりません。", Data[num].AxisName);
				throw new ApplicationException(Mess);
			}
			axis_pos = CAxis[AxisIndex].Line[rDir, ax_line].Distance;

			divide_type = Data[num].DivideType;
			divide = Data[num].Divide;
			if(Dir==c.Y) divide_type = 3 - divide_type;
			switch (divide_type)
			{
				default:
				case 0:
					p2 = axis_pos - divide;
					p1 = p2 - wid;
					break;
				case 1:
					p2 = axis_pos + divide;
					p1 = p2 - wid;
					break;
				case 2:
					p1 = axis_pos - divide;
					p2 = p1 + wid;
					break;
				case 3:
					p1 = axis_pos + divide;
					p2 = p1 + wid;
					break;
			}

			if (Dir == c.X)
			{
				y1 = p1; y2 = p2;
				x1 = Data[num].Side[c.START].p2;
				x2 = Data[num].Side[c.END].p1;
				Data[num].length = x2 - x1;
				Data[num].Side[c.START].Wideth = y2 - y1;
				Data[num].Side[c.END].Wideth = y2 - y1;
			}
			else
			{
				x1 = p1; x2 = p2;
				y1 = Data[num].Side[c.START].p2;
				y2 = Data[num].Side[c.END].p1;
				Data[num].length = y2 - y1;
				Data[num].Side[c.START].Wideth = x2 - x1;
				Data[num].Side[c.END].Wideth = x2 - x1;

			}
			Data[num].x1 = x1; Data[num].y1 = y1; Data[num].x2 = x2; Data[num].y2 = y2;
		
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 斜め梁の四隅の座標を得る
		/// </summary>
		/// <param name="rx1"></param>
		/// <param name="ry1"></param>
		/// <param name="rx2"></param>
		/// <param name="ry2"></param>
		/// <param name="width"></param>
		/// <returns></returns>
		static public Point[] GetSlantCorner(int rx1, int ry1, int rx2, int ry2, int width)
		{
			int dx = rx2 - rx1;
			int dy = ry2 - ry1;
			double angle = Math.Atan2(dy, dx);
			double r = (double)width / 2;

			Point[] point = new Point[5];

			int x = (int)(rx1 + r * Math.Cos(angle + Math.PI / 2) + 0.5);
			int y = (int)(ry1 + r * Math.Sin(angle + Math.PI / 2) + 0.5);
			point[0] = new Point(x, y);
			point[4] = new Point(x, y);

			x = (int)(rx1 + r * Math.Cos(angle - Math.PI / 2) + 0.5);
			y = (int)(ry1 + r * Math.Sin(angle - Math.PI / 2) + 0.5);
			point[1] = new Point(x, y);

			x = (int)(rx2 + r * Math.Cos(angle - Math.PI / 2) + 0.5);
			y = (int)(ry2 + r * Math.Sin(angle - Math.PI / 2) + 0.5);
			point[2] = new Point(x, y);

			x = (int)(rx2 + r * Math.Cos(angle + Math.PI / 2) + 0.5);
			y = (int)(ry2 + r * Math.Sin(angle + Math.PI / 2) + 0.5);
			point[3] = new Point(x, y);


			return point;
		}



		#region UnDo

		private List<List<DataArray>> _buffer = new List<List<DataArray>>();

		public void Stack()
		{
			var data = new List<DataArray>();
			foreach (var dataarray in this.Data) data.Add(dataarray.Clone());

			_buffer.Add(data);
			if (_buffer.Count > 20)
			{
				_buffer.Remove(_buffer.First());
			}
		}

		public void UnDo()
		{
			if (_buffer.Count != 0)
			{
				this.Data = new List<DataArray>();
				this.Data = _buffer.Last();
				_buffer.Remove(this.Data);
			}
		}

		public void UnDoClear()
		{
			_buffer.Clear();
		}

		#endregion

	}

	//----------------------------------------------------------------------------------------------------------------------
	#region データタイプ

	/// <summary>
	/// データタイプクラス
	/// </summary>
	public class TeiOrderBase
	{
		public int type; //定着タイプ
		public int L1;   //L1定着長さ
		public int L2;   //L2定着長さ
		public int L3;   //L3定着長さ
		public int Nige; //テールの逃げ
		public int La;   //La定着長さ
		public TeityakuNigeTypes NigeType = TeityakuNigeTypes.Nige;

		/////////////////////////////////////
		/// <summary>
		/// クラスのデータをコピーする
		/// </summary>
		/// <param name="data"></param>
		public void Copy(TeiOrderBase data)
		{
			type = data.type;
			L1 = data.L1;
			L2 = data.L2;
			L3 = data.L3;
			La = data.La;
			Nige = data.Nige;
			NigeType = data.NigeType;
		}

		public TeiOrderBase Clone()
		{
			var item = (TeiOrderBase)this.MemberwiseClone();
			return item;
		}

		public bool Equal(TeiOrderBase data)
		{
			if (this.type != data.type) return false;
			if (this.L1 != data.L1) return false;
			if (this.L2 != data.L2) return false;
			if (this.L3 != data.L3) return false;
			if (this.Nige != data.Nige) return false;
			if (this.NigeType != data.NigeType) return false;

			return true;
		}
	}

	/// <summary>
	/// データタイプクラス
	/// </summary>
	public class YoOrderBase
	{
		public GirderPosTypes Lo_pos; //内法の分割点 [0]:Lo/4 [1]:Lo/3 [2]:Lo/6 [3]:0.1Lo [4]:0.15Lo [5]:0.3Lo [6]:任意
		public double dPosition = 0.0F;
		public int yotyou; //余長

		/// <summary>
		/// クラスのデータをコピーする
		/// </summary>
		/// <param name="data"></param>
		public void Copy(YoOrderBase data)
		{
			Lo_pos = data.Lo_pos;
			dPosition = data.dPosition;
			yotyou = data.yotyou;
		}

		public YoOrderBase Clone()
		{
			var item = (YoOrderBase)this.MemberwiseClone();
			return item;
		}


	}
	#endregion データタイプ 終わり

	public class DataNormalize
	{
		private GirBlock _CGirBlock;
		private GirBody _CGirBody;

		public DataNormalize(GirBlock block, GirBody body)
		{
			_CGirBlock = block;
			_CGirBody = body;

			Normalize();
		}

		private void Normalize()
		{
			for (int bl = 0; bl < _CGirBlock.DataMax; bl++)
			{
				for (int sp = 0; sp < _CGirBlock[bl].GirBodyMax; sp++)
				{
					int span = _CGirBody.GetGirBodyIndex(_CGirBlock[bl].GirBodyList[sp]);
					if (span == -1) continue;
					_CGirBody[span].BlockNum = _CGirBlock[bl].Num;
				}
			}
		}

	}



}
