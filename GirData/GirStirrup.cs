using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

using ATSCommon;
using DataReadWrite;

namespace GirData
{
	//0:キャプタイ 1:継手の在るスターラップ(F等) 2:スターラップ 3:中子 4:幅止め 5:吊上げ筋 6:中子(上)
	public enum StirrupCategorys { Empty = -1, Captai = 0, UwaStirrup = 1, Stirrup = 2, Nakago = 3, Habadome = 4, TsuriageHorizon = 5, UwaNakago = 6, TsuriageVertical = 7 }

	//0:一般部 1:カプラ部
	public enum CouplerCategorys { Empty = -1, Normal = 0, Coupler = 1 }
	
	
	public class GirStirrup
	{
		private int _data_start, _data_end;
		////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コンストラクタ
		/// </summary>
		/// <param name="max"></param>
		public GirStirrup()
		{
			Data = new List<DataArray>();
			
			_data_start = -1;
			_data_end = -1;

			SetComputeTime();
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// インデクサ
		/// </summary>
		/// <param name="index"></param>
		/// <returns></returns>
		public DataArray this[int index]
		{
			get
			{
				if (index < 0 || index >= Data.Count) throw new Exception("スターラップに境界外のインデックスが指定されました。");
				return Data[index];
			}
		}

		//----------------------------------------------------------------------------------------------------------------------
		#region データ部分

		public int DataMax
		{
			get { return Data.Count; }
		}
		public List<DataArray> Data;
		public class DataArray
		{
			public int Number; //識別番号
			public int keijou; //加工形状
			public int AK_keijou;
			public StirrupCategorys  cat; //0:キャプタイ 1:継手の在るスターラップ(F等) 2:スターラップ 3:中子 4:幅止め 5:吊上げ筋 6:中子(上)
			public CouplerCategorys CouplerCat; //0:一般部 1:カプラ部

			public int num; //本数
			public int Dm; //径
			public int Strong; //強度タイプ 1:D 2:S 3:H 4:U
			public int pitch; //ピッチ
			public int[] work = new int[2] { 0, 0 }; //働き寸法 横×縦 (T,Fでは0番だけ使用)
			public int length; //実長

			public int SpanNum; //梁番号
			public int[] SpanPos = new int[2]; // START|END //0:START 1:END 2:CENTER

			public int[] position = new int[2]; // Pitch割りの座標 //表示の際にも利用できる

			public int ConstructionSection; //工区
			public NejiZairais NejiZairai = NejiZairais.Zairai;

			public int UtituguDan = 0; //打継の何段目か。本数をまとめるのに使う(ハンチの中子用) //結局使ってない


			public int HaunchID = -1;

			public int GetRodFormNum(int[] hataraki)
			{
				int result;

				switch (keijou)
				{
					default: result = 0; break;
					case c.ROD_YOUSETSU:
						hataraki[0] = work[1];
						hataraki[1] = work[0];
						result = 480;
						break;
					case c.ROD_Z:
						hataraki[0] = work[1];
						hataraki[1] = work[0];
						result = 21;
						break;
					case c.ROD_H:
						hataraki[0] = work[1];
						hataraki[1] = work[0];
						result = 23;
						break;
					case c.ROD_L:
						hataraki[0] = work[0];
						hataraki[1] = work[1];
						result = 346;
						break;
					case c.ROD_L135:
						hataraki[0] = work[0];
						hataraki[1] = work[1];
						result = 347;
						break;
					case c.ROD_L90:
						hataraki[0] = work[0];
						hataraki[1] = work[1];
						result = 31;
						break;
					case c.ROD_BR:
						hataraki[0] = 0;
						hataraki[1] = work[0];
						hataraki[2] = work[1];
						result = 29;
						break;
					case c.ROD_U180:
						hataraki[0] = work[1];
						hataraki[1] = work[0];
						hataraki[2] = work[1];
						result = 25;
						break;
					case c.ROD_U135:
						hataraki[0] = work[1];
						hataraki[1] = work[0];
						hataraki[2] = work[1];
						hataraki[3] = 135;
						result = 26;
						break;
					case c.ROD_U110:
						hataraki[0] = work[1];
						hataraki[1] = work[0];
						hataraki[2] = work[1];
						hataraki[3] = 110;
						result = 26;
						break;
					case c.ROD_U90:
						hataraki[0] = work[1];
						hataraki[1] = work[0];
						hataraki[2] = work[1];
						result = 27;
						break;
					case c.ROD_E:
						hataraki[0] = work[0];
						result = 230;
						break;
					case c.ROD_AH:
						hataraki[0] = work[0];
						result = 231;
						break;
					case c.ROD_BE:
						hataraki[0] = 0;
						hataraki[1] = work[0];
						hataraki[2] = 0;
						result = 3;
						break;
					case c.ROD_T:
						hataraki[0] = work[0];
						result = 8;
						break;
					case c.ROD_F:
						hataraki[0] = work[0];
						result = 9;
						break;
				}

				return result;
			}


		}

		/// <summary>
		/// インスタンス作成時、通常ファイル読み込み時に文字列を取得
		/// インスタンス作成時の時刻は、計算が掛けられた時刻として取得
		/// 読み込み時の時刻は、過去に最後に計算が掛けられた時刻として取得
		/// ※注意：鉄筋の編集によるタイムスタンプの更新は行わない考え。
		/// </summary>
		public string LastComputeTime; //計算が掛けられた時刻

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// タイムスタンプを取得する
		/// </summary>
		public void SetComputeTime()
		{
			DateTime time = DateTime.Now;
			LastComputeTime = time.ToFileTime().ToString();
		}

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



		#endregion データ部分 終わり
		//----------------------------------------------------------------------------------------------------------------------

		#region Operation

		/// <summary>
		/// コピー
		/// </summary>
		/// <param name="src"></param>
		/// <param name="dec"></param>
		public static void Copy(DataArray src, DataArray dec)
		{
			dec.Number = src.Number;
			dec.keijou = src.keijou;
			dec.AK_keijou = src.AK_keijou;
			dec.cat = src.cat;
			dec.CouplerCat = src.CouplerCat;
			dec.num = src.num;
			dec.Dm = src.Dm;
			dec.Strong = src.Strong;
			dec.pitch = src.pitch;
			dec.work[0] = src.work[0];
			dec.work[1] = src.work[1];
			dec.length = src.length;
			dec.SpanNum = src.SpanNum;
			dec.SpanPos[0] = src.SpanPos[0];
			dec.SpanPos[1] = src.SpanPos[1];
			dec.position[0] = src.position[0];
			dec.position[1] = src.position[1];
			dec.ConstructionSection = src.ConstructionSection;
			dec.NejiZairai= src.NejiZairai;

		}


		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 新しいスターラップを作成する
		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public int CreateStirrup()
		{
			int st, i; int Num = -1, nummax = 0;
			bool flg;
			int index;
			//--使われていない最小のNumを探す
			for (st = 0; st < DataMax; st++)
			{
				if (Data[st].Number > 0 && Data[st].Number > nummax)
				{
					nummax = Data[st].Number;
				}
			}
			nummax++;
			Num = nummax;
			for (i = 1; i < nummax; i++)
			{
				flg = false;
				for (st = 0; st < DataMax; st++)
				{
					if (Data[st].Number > 0 && Data[st].Number == i)
					{
						flg = true; break;
					}
				}
				if (flg == false)
				{
					Num = i; break;
				}
			}
			//----------------------------------
			index = AddNewDataArray();
			Data[index].Number = Num;

			return index;
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// スターラップにデータをセットする
		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public void SetStrAll(GirSpec CSpec, int index, int keijou, StirrupCategorys cat, int num, int pitch, int Dm, int Strong,
			int[] hataraki, int length, int SpanNum, int[] SpanPos, int[] position, int AK_keijou)
		{
			Data[index].keijou = keijou;
			Data[index].AK_keijou = AK_keijou;
			Data[index].cat = cat;
			Data[index].num = num;
			Data[index].Dm = Dm;
			Data[index].Strong = Strong;
			Data[index].pitch = pitch;
			Data[index].work[0] = hataraki[0];
			Data[index].work[1] = hataraki[1];
			Data[index].length = length;
			Data[index].SpanNum = SpanNum;
			Data[index].SpanPos[0] = SpanPos[0];
			Data[index].SpanPos[1] = SpanPos[1];
			Data[index].position[0] = position[0];
			Data[index].position[1] = position[1];
			Data[index].CouplerCat = 0;
			Data[index].ConstructionSection = 0;
			Data[index].NejiZairai = CSpec.CNejiZairai.GetNejiZairais((RodKinds)Strong, Dm);

			//表示用の働きをまるめる
			Data[index].work[0] = ((Data[index].work[0] + 9) / 10) * 10;
			Data[index].work[1] = ((Data[index].work[1] + 9) / 10) * 10;
		}

		//座標を返す
		public int GetStrPos(int index, int sid)
		{
			if (index < 0) return -1;
			if (Data[index].Number <= 0) return -1;
			return Data[index].position[sid];
		}

		//スパンでの位置を返す
		public int GetStrSpanPos(int index, int sid)
		{
			if (index < 0) return -1;
			if (Data[index].Number <= 0) return -1;
			return Data[index].SpanPos[sid];
		}

		public //働きを返す
		int GetStrHataraki(int index, int offset)
		{
			if (index < 0) return -1;
			if (Data[index].Number <= 0) return -1;
			return Data[index].work[offset];
		}

		//切寸を返す
		public int GetStrLength(int index)
		{
			if (index < 0) return -1;
			if (Data[index].Number <= 0) return -1;
			return Data[index].length;
		}

		public //本数を返す
		int GetStrNum(int index)
		{
			if (index < 0) return -1;
			if (Data[index].Number <= 0) return -1;
			return Data[index].num;
		}

		public //本数をセットする
		void SetStrNum(int index, int Num)
		{
			if (index < 0) return;
			if (Data[index].Number <= 0) return;

			Data[index].num = Num;
		}


		//表示用の径と強度タイプを文字列で返す
		public string GetStrDmString(int index)
		{
			string str;
			string[] st = new string[] { "D", "S", "H", "U" };

			if (index < 0) return "";
			if (Data[index].Number <= 0) return "";
			str = String.Format("{0}{1}", st[Data[index].Strong - 1], Data[index].Dm);
			return str;
		}

		//形状を返す
		public int GetStrKeijou(int index)
		{
			if (index < 0) return -1;
			if (Data[index].Number <= 0) return -1;
			return Data[index].keijou;
		}

		//スパン番号を返す
		public int GetStrSpanNum(int index)
		{
			if (index < 0) return -1;
			if (Data[index].Number <= 0) return -1;
			return Data[index].SpanNum;
		}

		//カテゴリーを返す
		public StirrupCategorys GetStrCat(int index)
		{
			if (index < 0) return StirrupCategorys.Empty;
			if (Data[index].Number <= 0) return StirrupCategorys.Empty;
			return Data[index].cat;
		}

		//強度を返す
		public int GetStrStrong(int index)
		{
			if (index < 0) return -1;
			if (Data[index].Number <= 0) return -1;
			return Data[index].Strong;
		}

		//径を返す
		public int GetStrDm(int index)
		{
			if (index < 0) return -1;
			if (Data[index].Number <= 0) return -1;
			return Data[index].Dm;
		}

		//識別番号からインデックスを返す
		public int GetStrIndex(int ID)
		{
			int index;
			int start = 0;
			int end = DataMax - 1;

			if (_data_start != -1) start = _data_start;
			if (_data_end != -1) end = _data_end;

			for (index = start; index <= end; index++)
			{
				if (Data[index].Number == ID) return index;
			}

			return -1;
		}

		public void SetStirrupStartEnd(int start, int end)
		{
			_data_start = start;
			_data_end = end;
		}

		//カプラーカテゴリーを返す
		public CouplerCategorys GetStrCouplerCat(int index)
		{
			if (index < 0) return CouplerCategorys.Empty;

			return Data[index].CouplerCat;
		}


		//修正したプロパティーをセットする
		public void SetStrProperty(int index, int strong, int Dm, int Work1, int Work2, int length, int num,
			int keijou, int AK_keijou)
		{
			if (index < 0) return;
			if (Data[index].Number <= 0) return;

			Data[index].Strong = strong;
			Data[index].Dm = Dm;
			Data[index].work[0] = Work1;
			Data[index].work[1] = Work2;
			Data[index].length = length;
			Data[index].num = num;
			Data[index].keijou = keijou;
			Data[index].AK_keijou = AK_keijou;
		}

		//指定したスターラップを削除する
		public void DeleteStirrup(int index)
		{
			Data[index].Number = 0;
		}

		/// <summary>
		/// 同じ種類の鉄筋をまとめる
		/// </summary>
		public void DoCompress()
		{
			List<DataArray> DelList = new List<DataArray>();
			for (int a = 0; a < DataMax - 1; a++)
			{
				if (Data[a].num == 0) continue;
				for (int b = a + 1; b < DataMax; b++)
				{
					if (CompareRod(a, b))
					{
						Data[a].num += Data[b].num;
						Data[b].num = 0;
						DelList.Add(Data[b]);
					}
				}
			}
			foreach (DataArray data in DelList)
			{
				Data.Remove(data);
			}

		}

		private bool CompareRod(int a, int b)
		{
			return Data[a].keijou == Data[b].keijou &&
				Data[a].AK_keijou == Data[b].AK_keijou &&
				Data[a].cat == Data[b].cat &&
				Data[a].CouplerCat == Data[b].CouplerCat &&
				Data[a].Dm == Data[b].Dm &&
				Data[a].Strong == Data[b].Strong &&
				Data[a].pitch == Data[b].pitch &&
				Data[a].work[0] == Data[b].work[0] &&
				Data[a].work[1] == Data[b].work[1] &&
				Data[a].length == Data[b].length &&
				Data[a].SpanNum == Data[b].SpanNum &&
				Data[a].SpanPos[0] == Data[b].SpanPos[0] &&
				Data[a].SpanPos[1] == Data[b].SpanPos[1] &&
				Data[a].position[0] == Data[b].position[0] &&
				Data[a].position[1] == Data[b].position[1] &&
				Data[a].NejiZairai== Data[b].NejiZairai &&
				Data[a].ConstructionSection == Data[b].ConstructionSection;
		}

		#endregion


		#region ファイル操作

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// スターラップのデータを保存する
		/// </summary>
		public bool SaveStirrup(string Filename)
		{
			DataWrite DW = new DataWrite();

			int str, strmax, count;

			if (DW.Open(Filename) == false) return false;

			for (str = 0, strmax = 0; str < DataMax; str++)
			{ //実在するスターラップの数を得る
				if (Data[str].Number <= 0) continue;
				strmax++;
			}

			DW.dString(":: GirStirrup format Version 1.00 ::\n");

			DW.dWrite("StirrupMax", strmax, 5);
			DW.dEnter();

			for (str = 0, count = 0; str < DataMax; str++)
			{
				if (Data[str].Number <= 0) continue;
				DW.dString("+++");
				DW.dWrite("No.", count++, 5);
				DW.dWrite("StirrupNum", Data[str].Number, 5);
				DW.dString("+++"); DW.dEnter();
				DW.dWrite("LastCreateTime", LastComputeTime, 30);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("Keijou", Data[str].keijou, 5);
				DW.dWrite("AK_Keijou", Data[str].AK_keijou, 5);
				DW.dWrite("Cat", (int)Data[str].cat, 3);
				DW.dWrite("CouplerCat", (int)Data[str].CouplerCat, 3);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("Num", Data[str].num, 5);
				DW.dWrite("Dm", Data[str].Dm, 3);
				DW.dWrite("Strong", Data[str].Strong, 3);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("Pitch", Data[str].pitch, 5);
				DW.dWrite("Work1", Data[str].work[0], 7);
				DW.dWrite("Work2", Data[str].work[1], 7);
				DW.dWrite("Length", Data[str].length, 7);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("SpanNum", Data[str].SpanNum, 5);
				DW.dWrite("SpanPosStart", Data[str].SpanPos[c.START], 3);
				DW.dWrite("SpanPosEnd", Data[str].SpanPos[c.END], 3);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("PositionStart", Data[str].position[c.START], 7);
				DW.dWrite("PositionEnd", Data[str].position[c.END], 7);
				DW.dEnter();
				DW.dWrite("UtitugiDanNum", Data[str].UtituguDan, 5);
				DW.dEnter();

				DW.dWrite("ConstructionSection", Data[str].ConstructionSection, 5);
				DW.dEnter();
				DW.dWrite("NejiZairai", (int)Data[str].NejiZairai, 5);
				DW.dEnter();
				DW.dWrite("HaunchID", Data[str].HaunchID, 5);
				DW.dEnter();

			}

			DW.Close();
			return true;
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// スターラップを読み込む
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool LoadStirrup(string Filename)
		{
			DataRead DR = new DataRead();
			string Name, str;
			int num; float fnum;
			int index = 0;

			if (DR.Open(Filename) == false) return false;


			while (DR.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "StirrupMax") for(int i=0;i<num;i++) AddNewDataArray();
				if (Name == "No.") index = num;
				if (Name == "StirrupNum") Data[index].Number = num;
				if (Name == "LastCreateTime") LastComputeTime = str;
				if (Name == "Keijou") Data[index].keijou = num;
				if (Name == "AK_Keijou") Data[index].AK_keijou = num;
				if (Name == "Cat") Data[index].cat = (StirrupCategorys)num;
				if (Name == "CouplerCat") Data[index].CouplerCat = (CouplerCategorys)num;
				if (Name == "Num") Data[index].num = num;
				if (Name == "Dm") Data[index].Dm = num;
				if (Name == "Strong") Data[index].Strong = num;
				if (Name == "Pitch") Data[index].pitch = num;
				if (Name == "Work1") Data[index].work[0] = num;
				if (Name == "Work2") Data[index].work[1] = num;
				if (Name == "Length") Data[index].length = num;
				if (Name == "SpanNum") Data[index].SpanNum = num;
				if (Name == "SpanPosStart") Data[index].SpanPos[c.START] = num;
				if (Name == "SpanPosEnd") Data[index].SpanPos[c.END] = num;
				if (Name == "PositionStart") Data[index].position[c.START] = num;
				if (Name == "PositionEnd") Data[index].position[c.END] = num;
				if (Name == "UtitugiDanNum") Data[index].UtituguDan = num;

				if (Name == "ConstructionSection") Data[index].ConstructionSection = num;
				if (Name == "NejiZairai") Data[index].NejiZairai = (NejiZairais)num;
				if (Name == "HaunchID") Data[index].HaunchID = num;


			}
			DR.Close();

			return true;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// スターラップのデータ数をファイルから読み込む
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public int GetStirrupMax_FromFile(string Filename)
		{
			DataRead DR = new DataRead();
			string Name, str;
			int num; float fnum;
			int max= -1;

			if (DR.Open(Filename) == false) return -1;


			while (DR.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "StirrupMax") max = num;
			}
			DR.Close();

			return max;
		}


		public string GetTimeString_FromFile(string Filename)
		{
			DataRead DR = new DataRead();
			string Name, str;
			int num; float fnum;

			if (DR.Open(Filename) == false) return "";


			while (DR.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "LastCreateTime")
				{
					LastComputeTime = str;
					break;
				}
			}
			DR.Close();

			return LastComputeTime;
		}


		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// スターラップを追加で読み込む
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool AppendLoadStirrup(string Filename)
		{
			DataRead DR = new DataRead();
			string Name, str;
			int num; float fnum;
			int index = 0;
			int base_max = 0 ;

			if (DR.Open(Filename) == false) return false;

			base_max = DataMax;

			while (DR.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "StirrupMax") for (int i = 0; i < num; i++) AddNewDataArray();
				if (Name == "No.") index = base_max + num;
				if (Name == "StirrupNum") Data[index].Number = num;
				if (Name == "Keijou") Data[index].keijou = num;
				if (Name == "AK_Keijou") Data[index].AK_keijou = num;
				if (Name == "Cat") Data[index].cat = (StirrupCategorys)num;
				if (Name == "CouplerCat") Data[index].CouplerCat = (CouplerCategorys)num;
				if (Name == "Num") Data[index].num = num;
				if (Name == "Dm") Data[index].Dm = num;
				if (Name == "Strong") Data[index].Strong = num;
				if (Name == "Pitch") Data[index].pitch = num;
				if (Name == "Work1") Data[index].work[0] = num;
				if (Name == "Work2") Data[index].work[1] = num;
				if (Name == "Length") Data[index].length = num;
				if (Name == "SpanNum") Data[index].SpanNum = num;
				if (Name == "SpanPosStart") Data[index].SpanPos[c.START] = num;
				if (Name == "SpanPosEnd") Data[index].SpanPos[c.END] = num;
				if (Name == "PositionStart") Data[index].position[c.START] = num;
				if (Name == "PositionEnd") Data[index].position[c.END] = num;
				if (Name == "ConstructionSection") Data[index].ConstructionSection = num;
			}
			DR.Close();

			return true;
		}

		#endregion

		//------------------------------------------------------------------------------------------------------------------------
		#region UnDo関連

		private List<DataArray>[] _UndoData = new List<DataArray>[5];
		private int _UndoCount;
		private int[] _Undo_DataMax = new int[5];

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// UnDo用データ領域の作成
		/// </summary>
		public void CreateUnDoMemory()
		{
			for (int i = 0; i < 5; i++)
			{
				_UndoData[i] = new List<DataArray>();
			}
			_UndoCount = 0;
		}

		public void NullUnDoMemory()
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

				// --------------------------------------------------------------
				dt.Number = data2[n].Number;
				dt.keijou = data2[n].keijou;
				dt.AK_keijou = data2[n].AK_keijou;
				dt.cat = data2[n].cat;
				dt.CouplerCat = data2[n].CouplerCat;
				dt.num = data2[n].num;
				dt.Dm = data2[n].Dm;
				dt.Strong = data2[n].Strong;
				dt.pitch = data2[n].pitch;
				dt.length = data2[n].length;
				dt.SpanNum = data2[n].SpanNum;
				for (int i = 0; i < 2; i++)
				{
					dt.work[i] = data2[n].work[i];
					dt.SpanPos[i] = data2[n].SpanPos[i];
					dt.position[i] = data2[n].position[i];
				}
				dt.ConstructionSection = data2[n].ConstructionSection;
				dt.NejiZairai= data2[n].NejiZairai;

				// --------------------------------------------------------------

				data1.Add(dt);

			}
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
					//_UndoData[_UndoCount - 1] = Data.ToList();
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



	}
}
