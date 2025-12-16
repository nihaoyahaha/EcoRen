using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

using ATSCommon;
using DataReadWrite;

namespace GirData
{
	public enum AncTypes { None = -1, Straight = 0, DownAnchor = 1, UpAnchor = 2, Plate = 3, THead = 4, DownHook = 5, UpHook = 6, DownAncHook = 7, UpAncHook = 8 }

	public enum ChVariableTypes { Position = 0, JointEnable, JointType, FreeJointType, CouplerType, ConstructionSection, Link, Dm, Strong, Delete }
	public enum ChSideTypes { Start = 0, End = 1, Empty = 2 }
	public enum SumJointTypes { Lap = 0, Assetsu = 1, Ace = 2, Epoch = 3, Boltops = 4, TopsJoint = 5, Yousetsu = 6, EGJoint = 7 }

	//カテゴリー 1:上筋 2:下筋 3:腹筋 4:補助筋 5:段取り筋
	public enum RodCategorys { Empty = -1, Uwa = 1, Shita = 2, Hara = 3, Hojo = 4, Dandori = 5, SlabOsae = 6 }

	public enum JointConstructionTypes { Normal = 0, PC = 1 }
	public enum RodSideCategorys { Start = 0, End = 1, Center = 2 }

	public enum NejiZairais { Zairai = 0, Neji = 1 }

	public class GirRod
	{
		private GirSpec _CGirSpec;

		private int _rod_start, _rod_end;

		/// <summary>
		/// コンストラクタ
		/// </summary>
		/// <param name="girspec"></param>
		public GirRod(GirSpec girspec)
		{
			_CGirSpec = girspec;

			Data = new List<DataArray>();

			_rod_start = -1;
			_rod_end = -1;

			SetComputeTime(); //インスタンス作成時にタイムスタンプを取得
		}

		/// <summary>
		/// インデクサ
		/// </summary>
		/// <param name="index"></param>
		/// <returns></returns>
		public DataArray this[int index]
		{
			get
			{
				if (index < 0 || index >= Data.Count)
				{
					throw new Exception("Rodデータに境界外のインデックスが指定されました。");
				}
				return Data[index];
			}
		}

		/// <summary>
		/// データ部分
		/// </summary>
		public int DataMax
		{
			get { return Data.Count; }
		}
		public List<DataArray> Data;
		public class DataArray
		{
			public DataArray()
			{
				Pos.ValueChanged += Pos_ValueChanged;
				JointType.ValueChanged += JointType_ValueChanged;
				FreeJointType.ValueChanged += FreeJointType_ValueChanged;
				CouplerType.ValueChanged += CouplerType_ValueChanged;
				Link.ValueChanged += Link_ValueChanged;
				JointEnable.ValueChanged += JointEnable_ValueChanged;
			}

			~DataArray()
			{
				Pos.ValueChanged -= Pos_ValueChanged;
				JointType.ValueChanged -= JointType_ValueChanged;
				FreeJointType.ValueChanged -= FreeJointType_ValueChanged;
				CouplerType.ValueChanged -= CouplerType_ValueChanged;
				Link.ValueChanged -= Link_ValueChanged;
				JointEnable.ValueChanged -= JointEnable_ValueChanged;
			}

			//鉄筋の番号:主にリンクに使う
			public int Num
			{
				get
				{
					return _ID;
				}
				set
				{
					int old = _ID;
					_ID = value;
					if (_ID == 0 || _ID < 0)
					{
						if (ValueChanged_int != null)
						{
							ChArgs<int> Args = new ChArgs<int>();

							Args.VariableType = ChVariableTypes.Delete;
							Args.SideType = ChSideTypes.Empty;
							Args.OldValue = old;
							Args.NewValue = value;

							ValueChanged_int(this, Args);
						}
					}
				}

			}


			public int SpanNum; //スパンの番号:主に定着・余長を決める際に使用する
			public int[] Sid = new int[2]; //鉄筋のスパン位置 //START:END 始端(0),中央(2),終端(1)
			public RodSideCategorys SideStart
			{
				get
				{
					return (RodSideCategorys)Sid[c.START];
				}
				set
				{
					Sid[c.START] = (int)value;
				}
			}
			public RodSideCategorys SideEnd
			{
				get
				{
					return (RodSideCategorys)Sid[c.END];
				}
				set
				{
					Sid[c.END] = (int)value;
				}
			}

			public RodCategorys Cat; //カテゴリー 1:上筋 2:下筋 3:腹筋 4:補助筋 5:段取り筋
			public NejiZairais NejiZairai = NejiZairais.Zairai;

			public int Level; //レベル 0 ～ max
			public int v_Index; //VerticalIndex 0 ～ max
			public bool IsPrimary; // TRUE:1段筋 FALSE:宙吊り筋
			public float[] ListPos = new float[2]; //X,Y//リストのグリッドから割り出した座標

			public int Width; //働き寸法
			public bool DispWidth; //表示モード FALSE:アンカー優先 TRUE:働き優先

			public bool bModify;

			//径
			public int Dm
			{
				get
				{
					return _Dm;
				}
				set
				{
					int old = _Dm;
					_Dm = value;
					if (ValueChanged_int != null)
					{
						ChArgs<int> Args = new ChArgs<int>();

						Args.VariableType = ChVariableTypes.Dm;
						Args.SideType = ChSideTypes.Empty;
						Args.OldValue = old;
						Args.NewValue = value;

						ValueChanged_int(this, Args);
					}
				}
			}

			//強度// 1:D 2:S 3:H 4:U
			public int Strong
			{
				get
				{
					return _Strong;
				}
				set
				{
					int old = _Strong;
					_Strong = value;
					if (ValueChanged_int != null)
					{
						ChArgs<int> Args = new ChArgs<int>();

						Args.VariableType = ChVariableTypes.Strong;
						Args.SideType = ChSideTypes.Empty;
						Args.OldValue = old;
						Args.NewValue = value;

						ValueChanged_int(this, Args);
					}
				}

			}

			//次の鉄筋へのリンク//START:END //リンク先の鉄筋番号
			public MyVariable<int> Link = new MyVariable<int>(2);

			//鉄筋の位置//START:END
			public MyVariable<int> Pos = new MyVariable<int>(2);

			//継手タイプ//START:END
			public MyVariable<int> JointType = new MyVariable<int>(2);

			//端部の継手はその鉄筋で集計するか？
			public MyVariable<bool> JointEnable = new MyVariable<bool>(2);

			//工区処理用の継手タイプ
			public MyVariable<JointType> FreeJointType = new MyVariable<JointType>(2);

			//カプラタイプ //機械継手のカプラタイプ 0:未使用 1:エース 2:エポック 3:ボルトップス 4:トップスジョイント
			public MyVariable<CouplerType> CouplerType = new MyVariable<CouplerType>(2);

			//継ぎ手の施工タイプ
			public JointConstructionTypes[] JointConstructionType = new JointConstructionTypes[2] { JointConstructionTypes.Normal, JointConstructionTypes.Normal };

			public AncTypes[] AncType = new AncTypes[2]; //アンカータイプ 0:アンカー無し 1:下アンカー 2:上アンカー(立上げ) 3:定着プレート 4:Ｔヘッドバー 5:下フック 6:上フック 7:下アンカーフック 8:上アンカーフック
			public int[] AncLen = new int[2]; //アンカー長さ//START:END
			public int Length; //実長

			//工区
			public int ConstructionSection
			{
				get { return _ConstructionSection; }
				set
				{
					int old = _ConstructionSection;
					_ConstructionSection = value;
					if (ValueChanged_int != null)
					{
						ChArgs<int> Args = new ChArgs<int>();

						Args.VariableType = ChVariableTypes.ConstructionSection;
						Args.SideType = ChSideTypes.Empty;
						Args.OldValue = old;
						Args.NewValue = value;

						ValueChanged_int(this, Args);
					}
				}

			}

			private int _ID;
			private int _ConstructionSection = 0;
			private int _Dm, _Strong;

			public class ChArgs<T> : EventArgs
			{
				public ChVariableTypes VariableType;
				public ChSideTypes SideType;
				public T OldValue;
				public T NewValue;
			}
			public delegate void ValueChangedEventHandler<T>(DataArray rod, ChArgs<T> e);
			public event ValueChangedEventHandler<int> ValueChanged_int = null;
			public event ValueChangedEventHandler<JointType> ValueChanged_JointType = null;
			public event ValueChangedEventHandler<bool> ValueChanged_bool = null;
			public event ValueChangedEventHandler<CouplerType> ValueChanged_CouplerType = null;

			private void Pos_ValueChanged(MyVariable<int> sender, MyVariable<int>.MyArgs e)
			{
				if (ValueChanged_int != null)
				{
					ChArgs<int> Args = new ChArgs<int>();

					Args.VariableType = ChVariableTypes.Position;
					Args.SideType = (ChSideTypes)e.element_num;
					Args.OldValue = e.OldValue;
					Args.NewValue = e.NewValue;

					ValueChanged_int(this, Args);
				}
			}
			private void JointType_ValueChanged(MyVariable<int> sender, MyVariable<int>.MyArgs e)
			{
				if (ValueChanged_int != null)
				{
					ChArgs<int> Args = new ChArgs<int>();

					Args.VariableType = ChVariableTypes.JointType;
					Args.SideType = (ChSideTypes)e.element_num;
					Args.OldValue = e.OldValue;
					Args.NewValue = e.NewValue;

					ValueChanged_int(this, Args);
				}
			}
			private void FreeJointType_ValueChanged(MyVariable<JointType> sender, MyVariable<JointType>.MyArgs e)
			{
				if (ValueChanged_JointType != null)
				{
					ChArgs<JointType> Args = new ChArgs<JointType>();

					Args.VariableType = ChVariableTypes.FreeJointType;
					Args.SideType = (ChSideTypes)e.element_num;
					Args.OldValue = e.OldValue;
					Args.NewValue = e.NewValue;

					ValueChanged_JointType(this, Args);
				}
			}
			private void CouplerType_ValueChanged(MyVariable<CouplerType> sender, MyVariable<CouplerType>.MyArgs e)
			{
				if (ValueChanged_int != null)
				{
					ChArgs<CouplerType> Args = new ChArgs<CouplerType>();

					Args.VariableType = ChVariableTypes.CouplerType;
					Args.SideType = (ChSideTypes)e.element_num;
					Args.OldValue = e.OldValue;
					Args.NewValue = e.NewValue;

					ValueChanged_CouplerType(this, Args);
				}
			}
			private void Link_ValueChanged(MyVariable<int> sender, MyVariable<int>.MyArgs e)
			{
				if (ValueChanged_int != null)
				{
					ChArgs<int> Args = new ChArgs<int>();

					Args.VariableType = ChVariableTypes.Link;
					Args.SideType = (ChSideTypes)e.element_num;
					Args.OldValue = e.OldValue;
					Args.NewValue = e.NewValue;

					ValueChanged_int(this, Args);
				}				
			}
			private void JointEnable_ValueChanged(MyVariable<bool> sender, MyVariable<bool>.MyArgs e)
			{
				if (ValueChanged_bool != null)
				{
					ChArgs<bool> Args = new ChArgs<bool>();

					Args.VariableType = ChVariableTypes.JointEnable;
					Args.SideType = (ChSideTypes)e.element_num;
					Args.OldValue = e.OldValue;
					Args.NewValue = e.NewValue;

					ValueChanged_bool(this, Args);
				}
			}

			public int GetRodFormNum(GirSpec CGirSpec, int[] length, out bool hataraki)
			{
				AncTypes[] rAncType = new AncTypes[2];
				int[] rAncLen = new int[2];
				int width;
				RodNameList RNL = new RodNameList();
				int DmIndex;

				hataraki = false;

				DmIndex = RNL.GetRodIndex(Dm);
				int SpecJointType = CGirSpec.GetJointType(DmIndex, Strong);

				for (int side = c.START; side <= c.END; side++)
				{
					rAncType[side] = this.AncType[side];
					if (rAncType[side] == AncTypes.Plate) rAncType[side] = AncTypes.Straight; //定着プレートは端部フリー
					rAncLen[side] = this.AncLen[side];
				}
				#region 組み合わせを少なくするため、端部タイプでソート
				if ((int)rAncType[c.START] > (int)rAncType[c.END])
				{
					AncTypes type = rAncType[c.START];
					rAncType[c.START] = rAncType[c.END];
					rAncType[c.END] = type;
					int anclen = rAncLen[c.START];
					rAncLen[c.START] = rAncLen[c.END];
					rAncLen[c.END] = anclen;
				}
				#endregion

				width = this.Width;
				if (rAncType[c.START] != AncTypes.THead && rAncType[c.END] != AncTypes.THead) width = ((width + 9) / 10) * 10; //Tヘッドバー以外なら働きを丸める


				/*public enum AncTypes {
				 * None = -1,
				 * Straight = 0, DownAnchor = 1, UpAnchor = 2,
				 * Plate = 3, THead = 4,
				 * DownHook = 5, UpHook = 6,
				 * DownAncHook = 7, UpAncHook = 8 }
				*/

				Teityakubans HeadType = CGirSpec.Teityakuban.Teityakuban;

				if (rAncType[c.START] == AncTypes.Straight)
				{
					#region ストレート
					switch (rAncType[c.END])
					{
						case AncTypes.Straight:
							length[0] = width;
							if (NejiZairai == NejiZairais.Neji) return 902;
							else return 1;
						case AncTypes.DownAnchor:
						case AncTypes.UpAnchor:
							#region 片アンカー
							hataraki = this.DispWidth;
							length[0] = rAncLen[c.END];
							length[1] = width;
							if (NejiZairai == NejiZairais.Neji) return 903;
							else return 2;
						#endregion
						case AncTypes.THead:
							length[0] = width; hataraki = true;
							if (HeadType == Teityakubans.THead)
							{
								if (NejiZairai == NejiZairais.Neji) return 1101;
								else return 1001;
							}
							else if (HeadType == Teityakubans.DBHead)
							{
								return 5000;
							}
							return 0;
						case AncTypes.DownHook:
						case AncTypes.UpHook:
							length[0] = width; hataraki = true;
							if (NejiZairai == NejiZairais.Neji) return 922;
							else return 101;
						case AncTypes.DownAncHook:
						case AncTypes.UpAncHook:
							length[0] = rAncLen[c.END];
							length[1] = width;
							hataraki = this.DispWidth;
							return 232; //ネジコン形状番号は無い
					}
					#endregion
				}
				if (rAncType[c.START] == AncTypes.DownAnchor)
				{
					#region 下アンカー
					switch (rAncType[c.END])
					{
						case AncTypes.DownAnchor:
							#region 両アンカー
							hataraki = true;
							length[0] = rAncLen[c.START];
							length[1] = width;
							length[2] = rAncLen[c.END];
							return 3;
						#endregion
						case AncTypes.UpAnchor:
							#region 両アンカー
							hataraki = true;
							length[0] = rAncLen[c.START];
							length[1] = width;
							length[2] = rAncLen[c.END];
							return 4;
						#endregion
						case AncTypes.THead:
							hataraki = true;
							length[0] = width;
							length[1] = rAncLen[c.START];
							if (HeadType == Teityakubans.THead)
							{
								if (NejiZairai == NejiZairais.Neji) return 1104;
								else return 1004;  //在来
							}
							else if (HeadType == Teityakubans.DBHead)
							{
								return 5002;
							}
							return 0;
						case AncTypes.DownHook:
							hataraki = true;
							length[0] = width;
							length[1] = rAncLen[c.START];
							return 232; //ネジコン形状なし
						case AncTypes.UpHook:
							hataraki = true;
							length[0] = rAncLen[c.START];
							length[1] = width;
							return 234; //ネジコン形状なし
						case AncTypes.DownAncHook:
							hataraki = true;
							length[0] = rAncLen[c.START];
							length[1] = width;
							length[2] = rAncLen[c.END];
							return 29; //ネジコン形状なし
						case AncTypes.UpAncHook:
							return 316;
					}
					#endregion
				}
				if (rAncType[c.START] == AncTypes.UpAnchor)
				{
					#region 上アンカー
					switch (rAncType[c.END])
					{
						case AncTypes.UpAnchor:
							#region 両アンカー
							hataraki = true;
							length[0] = rAncLen[c.START];
							length[1] = width;
							length[2] = rAncLen[c.END];
							return 3;
						#endregion
						case AncTypes.THead:
							hataraki = true;
							length[0] = width;
							length[1] = rAncLen[c.START];
							if (HeadType == Teityakubans.THead)
							{
								if (NejiZairai == NejiZairais.Neji) return 1104;
								else return 1004;  //在来
							}
							else if (HeadType == Teityakubans.DBHead)
							{
								return 5002;
							}
							return -1;
						case AncTypes.DownHook:
							hataraki = true;
							length[0] = rAncLen[c.START];
							length[1] = width;
							return 234; //ネジコン形状なし
						case AncTypes.UpHook:
							hataraki = true;
							length[0] = width;
							length[1] = rAncLen[c.START];
							return 232; //ネジコン形状なし
						case AncTypes.DownAncHook:
							return 316;
						case AncTypes.UpAncHook:
							hataraki = true;
							length[0] = rAncLen[c.START];
							length[1] = width;
							length[2] = rAncLen[c.END];
							return 29; //ネジコン形状なし
					}
					#endregion
				}
				if (rAncType[c.START] == AncTypes.THead)
				{
					switch (rAncType[c.END])
					{
						case AncTypes.DownHook:
						case AncTypes.UpHook:
							hataraki = true;
							length[0] = width;
							return 1003; //ネジコン形状なし
						case AncTypes.DownAncHook:
						case AncTypes.UpAncHook:
							return 0; //形状番号なし
						case AncTypes.THead:
							hataraki = true;
							length[0] = width;
							if (HeadType == Teityakubans.THead)
							{
								if (NejiZairai == NejiZairais.Neji) return 1102; //ネジコン
								return 1002; //在来
							}
							else if (HeadType == Teityakubans.DBHead)
							{
								return 5001;
							}
							return 0;
					}
				}

				hataraki = false;
				return -1;
			}

		}


		/// <summary>
		/// インスタンス作成時、通常ファイル読み込み時に文字列を取得
		/// インスタンス作成時の時刻は、計算が掛けられた時刻として取得
		/// 読み込み時の時刻は、過去に最後に計算が掛けられた時刻として取得
		/// ※注意：鉄筋の編集によるタイムスタンプの更新は行わない考え。
		/// </summary>
		public string LastComputeTime; //計算が掛けられた時刻

		//------------------------------------------------------------------------------------------------------------------------
		#region Common //////////////////////////////////////////////////////////////////////////////////////////////////////////////

		/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// タイムスタンプを取得する
		/// </summary>
		public void SetComputeTime()
		{
			DateTime time = DateTime.Now;
			LastComputeTime = time.ToFileTime().ToString();
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// コピーメソッド
		/// </summary>
		/// <param name="de"></param>
		/// <param name="so"></param>
		public void Copy(int de, int so)
		{
			Data[de].Num = Data[so].Num;
			Data[de].SpanNum = Data[so].SpanNum;
			for(int i=0;i<2;i++){
				Data[de].Pos[i] = Data[so].Pos[i];
				Data[de].JointType[i] = Data[so].JointType[i];
				Data[de].JointConstructionType[i] = Data[so].JointConstructionType[i];

				Data[de].FreeJointType[i] = Data[so].FreeJointType[i];
				Data[de].CouplerType[i] = Data[so].CouplerType[i];
				Data[de].Link[i] = Data[so].Link[i];
				Data[de].Sid[i] = Data[so].Sid[i];
				Data[de].JointEnable[i] = Data[so].JointEnable[i];
			
				Data[de].ListPos[i]=Data[so].ListPos[i];
				Data[de].AncType[i]=Data[so].AncType[i];
				Data[de].AncLen[i]=Data[so].AncLen[i];
			}
			Data[de].Dm = Data[so].Dm;
			Data[de].Cat=Data[so].Cat;
			Data[de].Strong=Data[so].Strong;
			Data[de].Level=Data[so].Level;
			Data[de].v_Index=Data[so].v_Index;
			Data[de].IsPrimary=Data[so].IsPrimary;

			Data[de].Width=Data[so].Width;
			Data[de].Length=Data[so].Length;
			Data[de].DispWidth=Data[so].DispWidth;
			Data[de].bModify = Data[so].bModify;

			Data[de].NejiZairai = Data[so].NejiZairai;

		}

		public class InfoBase
		{
			public int EixstLevelCount;
			public int[] v_index_num = new int[c.GIR_LEVEL_MAX]; //レベルごとのv_indexの数
		};
		public InfoBase info = new InfoBase();


		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 新しいデータを作成してインデックスを返す
		/// </summary>
		/// <returns></returns>
		public int AddNewDataArray()
		{
			DataArray NewData = new DataArray();
			NewData.ValueChanged_int += RodData_ValueChanged_int;
			NewData.ValueChanged_JointType += NewData_ValueChanged_JointType;
			NewData.ValueChanged_bool += NewData_ValueChanged_bool;
			NewData.ValueChanged_CouplerType += NewData_ValueChanged_CouplerType;

			Data.Add(NewData);

			int index = Data.IndexOf(NewData);

			return index;
		}


		/// <summary>
		/// 比較して違いがあれば真
		/// </summary>
		/// <param name="data1"></param>
		/// <param name="data2"></param>
		/// <returns></returns>
		static public bool Compare(DataArray data1, DataArray data2)
		{
			if (data1.Num != data2.Num) return true;
			if (data1.SpanNum != data2.SpanNum) return true;
			for (int i = 0; i < 2; i++)
			{
				if (data1.Pos[i] != data2.Pos[i]) return true;
				if (data1.JointType[i] != data2.JointType[i]) return true;
				if (data1.JointConstructionType[i] != data2.JointConstructionType[i]) return true;

				if (data1.FreeJointType[i] != data2.FreeJointType[i]) return true;
				if (data1.CouplerType[i] != data2.CouplerType[i]) return true;
				if (data1.Link[i] != data2.Link[i]) return true;
				if (data1.Sid[i] != data2.Sid[i]) return true;
				if (data1.JointEnable[i] != data2.JointEnable[i]) return true;

				if (data1.ListPos[i] != data2.ListPos[i]) return true;
				if (data1.AncType[i] != data2.AncType[i]) return true;
				if (data1.AncLen[i] != data2.AncLen[i]) return true;
			}
			if (data1.Dm != data2.Dm) return true;
			if (data1.Cat != data2.Cat) return true;
			if (data1.Strong != data2.Strong) return true;
			if (data1.Level != data2.Level) return true;
			if (data1.v_Index != data2.v_Index) return true;
			if (data1.IsPrimary != data2.IsPrimary) return true;

			if (data1.Width != data2.Width) return true;
			if (data1.Length != data2.Length) return true;
			if (data1.DispWidth != data2.DispWidth) return true;
			if (data1.bModify != data2.bModify) return true;
			if (data1.ConstructionSection != data2.ConstructionSection) return true;
			if (data1.NejiZairai != data2.NejiZairai) return true;

			return false;
		}

		#endregion
		//------------------------------------------------------------------------------------------------------------------------

		//------------------------------------------------------------------------------------------------------------------------
		#region RodOperation メソッド

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 新規の鉄筋データを作成する
		/// </summary>
		/// <param name="level"></param>
		/// <param name="v_index"></param>
		/// <param name="Dm"></param>
		/// <param name="Strong"></param>
		/// <param name="cat"></param>
		/// <param name="pos_st"></param>
		/// <param name="pos_ed"></param>
		/// <param name="sid_st"></param>
		/// <param name="sid_ed"></param>
		/// <param name="IsPrimary"></param>
		/// <param name="SpanNum"></param>
		/// <param name="ListPos"></param>
		/// <returns></returns>
		public int CreateRod(int level, int v_index,
			int Dm, int Strong, RodCategorys cat, int pos_st, int pos_ed, int sid_st, int sid_ed, bool IsPrimary, int SpanNum, float[] ListPos)
		{
			int rd, i; int Num = -1, nummax = 0;
			bool flg;
			//--使われていない最小のNumを探す
			for (rd = 0; rd < DataMax; rd++)
			{
				if (Data[rd].Num > 0 && Data[rd].Num > nummax)
				{
					nummax = Data[rd].Num;
				}
			}
			nummax++;
			Num = nummax;
			for (i = 1; i < nummax; i++)
			{
				flg = false;
				for (rd = 0; rd < DataMax; rd++)
				{
					if (Data[rd].Num > 0 && Data[rd].Num == i)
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

			int index = AddNewDataArray();

			Data[index].Num = Num;
			Data[index].SpanNum = SpanNum;
			Data[index].Level = level;
			Data[index].v_Index = v_index;
			Data[index].Dm = Dm;
			Data[index].Strong = Strong;
			Data[index].Cat = cat;
			Data[index].Pos[c.START] = pos_st;
			Data[index].Pos[c.END] = pos_ed;
			Data[index].Sid[c.START] = sid_st;
			Data[index].Sid[c.END] = sid_ed;
			Data[index].IsPrimary = IsPrimary;
			Data[index].ListPos[c.X] = ListPos[c.X];
			Data[index].ListPos[c.Y] = ListPos[c.Y];
			SetRodLength(index);

			return Num;
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 鉄筋の切寸をセットする
		/// </summary>
		/// <param name="index"></param>
		public void SetRodLength(int index)
		{
			const double PI = Math.PI;
			double D; //ダボ径
			double dabo_len, len;
			int hataraki;
			int DmIndex, Dm, DmStrong;
			RodNameList RNL = new RodNameList();
			Dm = Data[index].Dm;
			DmIndex = RNL.GetRodIndex(Dm);
			DmStrong = Data[index].Strong;
			//D = (double)((_CGirSpec.GetDaboInside(DmIndex, DmStrong) * 1.2) * Dm);
			//dabo_len = D / 2 + Dm - ((D + Dm) * PI) / 4.0;

			hataraki = Math.Abs(Data[index].Pos[c.END] - Data[index].Pos[c.START]);
			Data[index].Width = hataraki;

			len = (double)(hataraki);
			int AncNobi = _CGirSpec.GetOEMAnchorNobi(DmIndex, DmStrong);
			if (Data[index].AncType[c.START] == AncTypes.DownAnchor || Data[index].AncType[c.START] == AncTypes.UpAnchor ||
				Data[index].AncType[c.START] == AncTypes.DownAncHook || Data[index].AncType[c.START] == AncTypes.UpAncHook) len += Data[index].AncLen[c.START] - AncNobi;
			if (Data[index].AncType[c.END] == AncTypes.DownAnchor || Data[index].AncType[c.END] == AncTypes.UpAnchor ||
				Data[index].AncType[c.END] == AncTypes.DownAncHook || Data[index].AncType[c.END] == AncTypes.UpAncHook) len += Data[index].AncLen[c.END] - AncNobi;

			//フックのダボと余長
			D = (double)(_CGirSpec.GetDaboTanbu(DmIndex, DmStrong) * 1.2 * Dm);
			dabo_len = (D / 2.0 + Dm) - ((D + Dm) * PI / 2.0);

			int HookYotyou = _CGirSpec.GetOEMHookYotyou(DmIndex, DmStrong);
			int yotyou = _CGirSpec.GetMage180(DmIndex, DmStrong) * Dm;
			if (Data[index].AncType[c.START] == AncTypes.DownHook || Data[index].AncType[c.START] == AncTypes.UpHook ||
				Data[index].AncType[c.START] == AncTypes.DownAncHook || Data[index].AncType[c.START] == AncTypes.UpAncHook) len += HookYotyou;
			if (Data[index].AncType[c.END] == AncTypes.DownHook || Data[index].AncType[c.END] == AncTypes.UpHook ||
				Data[index].AncType[c.END] == AncTypes.DownAncHook || Data[index].AncType[c.END] == AncTypes.UpAncHook) len += HookYotyou;


			//Ｔヘッドバーの処理
			//len += _CGirSpec.GetTHeadBarHosei(DmIndex, DmStrong, Data[index].AncType[c.START], Data[index].AncType[c.END]);
			int[] JointType = new int[2] { Data[index].JointType[0], Data[index].JointType[1] };
			len += GetTHeadBarHosei(DmIndex, (int)Data[index].AncType[c.START], (int)Data[index].AncType[c.END], JointType);

			//------------------------------------------
			Data[index].Length = (int)(len + 0.5);
		}

		public int GetTHeadBarHosei(int DmIndex, int AncStart, int AncEnd, int [] joint_type)
		{
			string stMessage = "Ｔヘッドバー・ＤＢヘッドに用意されていない径が使用されました。";
			int JointType = 0; int len = 0;

			if (_CGirSpec == null)
			{
				throw new AtsException(stMessage);
			}
			else
			{
				if (_CGirSpec.Teityakuban.Teityakuban == Teityakubans.THead)
				{
					#region Ｔヘッド工法
					if (joint_type[c.START] == c.MACHINE || joint_type[c.END] == c.MACHINE) JointType = c.MACHINE;
					if (JointType == c.MACHINE)
					{ //ネジコン
						if (AncStart == 4 && AncEnd == 4)
						{ // 両アンカー
							switch (DmIndex)
							{
								case 2: len = 143; break;
								case 3: len = 165; break;
								case 4: len = 189; break;
								case 5: len = 209; break;
								case 6: len = 236; break;
								case 7: len = 263; break;
								case 8: len = 276; break;
								case 9: len = 301; break;
								case 10: len = 305; break;
								default:
									len = 0;
									throw new AtsException(stMessage);
							}
						}
						else
						{
							if (AncStart == 4 || AncEnd == 4)
							{ //片アンカー
								switch (DmIndex)
								{
									case 2: len = 74; break;
									case 3: len = 85; break;
									case 4: len = 97; break;
									case 5: len = 107; break;
									case 6: len = 120; break;
									case 7: len = 134; break;
									case 8: len = 141; break;
									case 9: len = 153; break;
									case 10: len = 155; break;
									default:
										len = 0;
										throw new AtsException(stMessage);
								}
							}
						}
					}
					else
					{ //在来
						if (AncStart == 4 && AncEnd == 4)
						{ // 両アンカー
							switch (DmIndex)
							{
								case 2: len = 145; break;
								case 3: len = 165; break;
								case 4: len = 183; break;
								case 5: len = 205; break;
								case 6: len = 228; break;
								case 7: len = 247; break;
								case 8: len = 271; break;
								case 9: len = 287; break;
								case 10: len = 303; break;
								default:
									len = 0;
									throw new AtsException(stMessage);
							}
						}
						else
						{
							if (AncStart == 4 || AncEnd == 4)
							{ //片アンカー
								switch (DmIndex)
								{
									case 2: len = 75; break;
									case 3: len = 85; break;
									case 4: len = 94; break;
									case 5: len = 105; break;
									case 6: len = 115; break;
									case 7: len = 126; break;
									case 8: len = 138; break;
									case 9: len = 146; break;
									case 10: len = 154; break;
									default:
										len = 0;
										throw new AtsException(stMessage);
								}
							}
						}
					}

					#endregion
				}
				else if (_CGirSpec.Teityakuban.Teityakuban == Teityakubans.DBHead)
				{
					#region DBHead
					if (AncStart == 4 && AncEnd == 4)
					{
						switch (DmIndex)
						{
							case 3: len = 50; break;
							case 4: len = 55; break;
							case 5: len = 60; break;
							case 6: len = 70; break;
							case 7: len = 80; break;
							case 8: len = 80; break;
							case 9: len = 90; break;
							case 10: len = 95; break;
							default:
								len = 0;
								throw new AtsException(stMessage);
						}
					}
					else if (AncStart == 4 || AncEnd == 4)
					{
						switch (DmIndex)
						{
							case 3: len = 19; break;
							case 4: len = 22; break;
							case 5: len = 25; break;
							case 6: len = 29; break;
							case 7: len = 32; break;
							case 8: len = 35; break;
							case 9: len = 38; break;
							case 10: len = 40; break;
							default:
								len = 0;
								throw new AtsException(stMessage);
						}
					}
					#endregion
				}
				else
				{
					throw new AtsException("未定義の定着板");
				}
			}

			return len;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// リンクを行う
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public void CreateRodLink(int pre, int next, int RootJointType)
		{
			int preindex, nextindex;
			preindex = GetRodIndex(pre);
			nextindex = GetRodIndex(next);
			if (preindex == -1 || nextindex == -1)
			{
				string str;
				str = String.Format("LinkError:: pre {0} next {1} :: preindex {2} nextindex {3}", pre, next, preindex, nextindex);
				throw new Exception(str);
			}
			Data[preindex].Link[c.END] = next;
			Data[nextindex].Link[c.START] = pre;
			//--------------------------------------------------------------------------------------------------------
			int iJointType, jt1, jt2;
			int[] Dm, dm, st;
			Dm = new int[2];
			dm = new int[2];
			st = new int[2];
			int ind;
			int j_len;
			RodNameList RNL = new RodNameList();

			if (RootJointType < 0)
			{ //継手タイプを外から指定されていない場合は仕様に基づく
				jt1 = GetRodJointType_forSpec(preindex);
				jt2 = GetRodJointType_forSpec(nextindex);
				iJointType = jt1 < jt2 ? jt1 : jt2; //継手の序列の小さいものが優先させる
			}
			else
			{
				iJointType = RootJointType; //指定が有る場合は指定を優先する
			}

			Dm[0] = Data[preindex].Dm; Dm[1] = Data[nextindex].Dm;
			st[0] = Data[preindex].Strong; st[1] = Data[nextindex].Strong;


			dm[0] = RNL.GetRodIndex(Dm[0]); dm[1] = RNL.GetRodIndex(Dm[1]);
			ind = Dm[0] < Dm[1] ? 0 : 1; //細径のインデックス

			if (RootJointType < 0)
			{ //指定なしの場合は自動で重ね継手にする
				//継手タイプが圧接の場合、2段階以上の径違いが有る場合は重ね継手に変更する必要がある
				//if (JointType == c.ASSETSU && Math.Abs(dm[0] - dm[1]) >= 2) JointType = c.KASANE;
				if (iJointType == c.ASSETSU)
				{
					if (_CGirSpec.Joint.AssetsuKeitigai.Mode == GirSpec.JointBase.AssetsuKeitigaiBase.Modes.TwoSize)
					{
						if (Math.Abs(dm[0] - dm[1]) >= 2) iJointType = c.KASANE;
					}
					else
					{
						if (Math.Abs(Dm[0] - Dm[1]) >= _CGirSpec.Joint.AssetsuKeitigai.Length) iJointType = c.KASANE;
					}
				}
			}


			Data[preindex].JointType[c.END] = iJointType;
			Data[nextindex].JointType[c.START] = iJointType;
			Data[preindex].JointConstructionType[c.END] = JointConstructionTypes.Normal;
			Data[nextindex].JointConstructionType[c.START] = JointConstructionTypes.Normal;

			Data[nextindex].Pos[c.START] = Data[preindex].Pos[c.END]; //後ろの鉄筋の始端を前の終端に合わせる
			Data[preindex].FreeJointType[c.END] = JointType.Kasane;
			Data[nextindex].FreeJointType[c.START] = JointType.Kasane;
			switch (iJointType)
			{
				case c.LAPHOOK:
				case c.KASANE:
					j_len = _CGirSpec.GetKasaneLength(dm[ind], st[ind]) * Dm[ind]; //重ね継手の長さ
					if (RootJointType != -2) Data[preindex].Pos[c.END] += j_len;
					else Data[nextindex].Pos[c.START] -= j_len; //調整のための呼び出しのとき 2度目は端部の移動が多いので戻す方向へ

					if (iJointType == (int)JointType.LapHook)
					{
						Data[preindex].AncType[c.END] = AncTypes.DownHook;
						Data[nextindex].AncType[c.START] = AncTypes.DownHook;
					}

					break;
				case c.ASSETSU:
					j_len = (int)(_CGirSpec.Joint.Hosei.AssetsuChijimi * Dm[ind] + 0.5); //圧接縮みしろ
					Data[nextindex].Pos[c.START] -= j_len;
					break;
				case c.MACHINE:
				case (int)JointType.Ace:
				case (int)JointType.Epoch:
				case (int)JointType.Boltops:
				case (int)JointType.TopsJoint:
				case (int)JointType.EGJoint:
				case (int)JointType.FreeF:
				case (int)JointType.FreeFS:
				case (int)JointType.Relay:
					j_len = _CGirSpec.Joint.Hosei.KikaiNobi; //機械継手伸びしろ
					Data[nextindex].Pos[c.START] += j_len;
					break;
				case c.YOUSETSU:
					j_len = _CGirSpec.Joint.Hosei.YousetsuNobi; //溶接継手伸びしろ
					Data[nextindex].Pos[c.START] += j_len;
					break;
			}
			SetRodLength(preindex);
			SetRodLength(nextindex);
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 鉄筋の情報を得る
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////

		//-----主に内部処理で必要になるもの-----------------------------------------


		// 鉄筋番号から鉄筋のインデックスを得る
		public int GetRodIndex(int Num)
		{
			int rd;
			int start = 0;
			int end = DataMax - 1;

			if (Num == 0) return -1;

			//複数のRodDataを読み込んでいる場合の範囲の処理
			if (_rod_start != -1) start = _rod_start;
			if (_rod_end != -1) end = _rod_end;

			for (rd = start; rd <=end; rd++)
			{
				if (Data[rd].Num == Num) return rd;
			}

			return -1;
		}

		/// <summary>
		/// 複数のRodDataを読み込んでいる場合の処理範囲
		/// </summary>
		/// <param name="start"></param>
		/// <param name="end"></param>
		public void SetRodStartEnd(int start, int end)
		{
			_rod_start = start;
			_rod_end = end;
		}

		// 継手タイプを得る ::仕様から
		public int GetRodJointType_forSpec(int index)
		{
			int dm, st;
			RodNameList RNL = new RodNameList();
			dm = RNL.GetRodIndex(Data[index].Dm);
			st = Data[index].Strong;

			switch (st)
			{
				case 1: return _CGirSpec.Joint.JointKind.rod_D[dm];
				case 2: return _CGirSpec.Joint.JointKind.rod_S[dm];
				case 3: return _CGirSpec.Joint.JointKind.rod_H[dm];
				case 4: return _CGirSpec.Joint.JointKind.rod_U[dm];
			}

			return -1;
		}


		//レベル内のvIndexの数を得る
		public int GetRodVIndexMaxAtLevel(int Level)
		{
			int rod;
			int vIndexMax;

			vIndexMax = 0;
			for (rod = 0; rod < DataMax; rod++)
			{
				if (Data[rod].Num <= 0) continue;
				if (Data[rod].Level != Level) continue;
				if (vIndexMax < Data[rod].v_Index) vIndexMax = Data[rod].v_Index;

			}

			return vIndexMax + 1;
		}


		// 鉄筋の座標を得る
		public int GetRodPos(int index, out int pos1, out int pos2)
		{
			pos1 = 0; pos2 = 0;
			if (Data[index].Num <= 0) return -1;
			pos1 = Data[index].Pos[c.START];
			pos2 = Data[index].Pos[c.END];

			return Data[index].Num;
		}

		public int GetRodPos(int index, int sid)
		{
			if (Data[index].Num <= 0) return -1;
			return Data[index].Pos[sid];
		}


		// レベルを返す
		public int GetRodLevel(int index)
		{
			if (Data[index].Num <= 0) return -1;
			return Data[index].Level;
		}

		// VerticalIndexを返す
		public int GetRodVIndex(int index)
		{
			if (Data[index].Num <= 0) return -1;
			return Data[index].v_Index;
		}

		// 鉄筋の径を返す
		public int GetRodDm(int index)
		{
			if (Data[index].Num <= 0) return -1;
			return Data[index].Dm;
		}

		// 鉄筋の強度タイプを返す
		public int GetRodStrongType(int index)
		{
			if (Data[index].Num <= 0) return -1;
			return Data[index].Strong;
		}

		// 表示用の鉄筋文字列を返す
		public string GetRodDmString(int index)
		{
			string[] st = new string[] { "D", "S", "H", "U" };
			string str;
			if (Data[index].Num == -1) return "DELETE";
			try
			{
				str = String.Format("{0}{1} {2}", st[Data[index].Strong - 1], Data[index].Dm, Data[index].Length);
			}
			catch
			{
				str = "ERROR";
			}

			#region Test View RodStrings

			//var rod = Data[index];
			//str = $"{rod.SideStart}<{st[rod.Strong-1]}{rod.Dm}>{rod.SideEnd}";

			#endregion


			return str;
		}

		// 鉄筋の継手タイプを得る -1 で継手なし sid: START:END
		public int GetRodJointType(int index, int sid)
		{
			if (Data[index].Link[sid] == 0) return -1; //リンク先がない場合は継手無し
			return Data[index].JointType[sid];
		}

		// アンカータイプを返す
		public AncTypes GetRodAncType(int index, int sid)
		{
			if (Data[index].Num <= 0) return AncTypes.None;
			return Data[index].AncType[sid];
		}

		// アンカー長さを返す
		public int GetRodAncLen(int index, int sid)
		{
			if (Data[index].Num <= 0) return -1;
			return Data[index].AncLen[sid];
		}

		//働き寸法を返す
		public int GetRodHatarkiLength(int index)
		{
			if (Data[index].Num <= 0) return -1;
			return Data[index].Width;
		}

		//リンク先の鉄筋番号を返す
		public int GetRodLinkRodIndex(int index, int sid)
		{
			if (Data[index].Num <= 0) return -1;
			if (Data[index].Link[sid] <= 0) return -1;
			else return GetRodIndex(Data[index].Link[sid]);
		}

		//鉄筋の識別番号を返す
		public int GetRodNum(int index)
		{
			if (index < 0) return -1;
			if (Data[index].Num <= 0) return -1;
			return Data[index].Num;
		}


		//鉄筋の切寸を返す
		public int GetRodLength(int index)
		{
			if (Data[index].Num <= 0) return -1;
			return Data[index].Length;
		}

		// 鉄筋が存在するスパン番号を返す
		public int GetRodSpanNum(int index)
		{
			if (Data[index].Num <= 0) return -1;
			return Data[index].SpanNum;
		}

		// スパン内で始端,中央,終端のいずれの場所にあるかを返す sid:鉄筋の始端側,終端側
		public int GetRodSide(int sid, int index)
		{
			if (Data[index].Num <= 0) return -1;
			return Data[index].Sid[sid];
		}

		// 一段筋かどうか
		public bool GetRodIsPrimary(int index)
		{
			if (Data[index].Num <= 0) return false;
			return Data[index].IsPrimary;
		}


		// リストグリッドから割り出した鉄筋の位置を得る
		public void GetRodListPosition(int index, ref float[] position)
		{
			if (Data[index].Num <= 0) return;
			position[c.X] = Data[index].ListPos[c.X];
			position[c.Y] = Data[index].ListPos[c.Y];
		}

		// 鉄筋のカテゴリーを返す
		public RodCategorys GetRodCat(int index)
		{
			if (Data[index].Num <= 0) return RodCategorys.Empty;
			return Data[index].Cat;
		}

		//++アンカーをセットする
		public void SetRodAnc(int index, int sid, AncTypes AncType, int AncLen)
		{
			Data[index].AncType[sid] = AncType;
			Data[index].AncLen[sid] = AncLen;
			SetRodLength(index);
			if (_CGirSpec != null)
			{
				Data[index].DispWidth = _CGirSpec.MarumeLen.HatarakiDispMode; 
			}
		}

		//++鉄筋の端部座標をセットする
		public void SetRodPos(int index, int sid, int pos)
		{
			Data[index].Pos[sid] = pos;
			SetRodLength(index);
		}

		//**継手を削除する
		public bool DeleteRodJoint(int index, int sid)
		{
			int prod, nrod; int link_rod;
			int Dm, Strong;

			if (index < 0) return false;

			if (Data[index].Num <= 0) return false;
			if (Data[index].Link[sid] <= 0) return false;

			if (sid == c.START)
			{
				prod = GetRodIndex(Data[index].Link[sid]);
				nrod = index;
			}
			else
			{ //c.END
				prod = index;
				nrod = GetRodIndex(Data[index].Link[sid]);
			}
			if (prod == -1 || nrod == -1) return false; //リンクが成立しない場合は処理を行わない

			//優先させる径と強度を得る
			if (Data[prod].Dm == Data[nrod].Dm)
			{
				Dm = Data[prod].Dm;
				if (Data[prod].Strong == Data[nrod].Strong)
				{
					Strong = Data[prod].Strong;
				}
				else
				{
					Strong = Data[prod].Strong > Data[nrod].Strong ? Data[prod].Strong : Data[nrod].Strong;
				}
			}
			else
			{
				Dm = Data[prod].Dm > Data[nrod].Dm ? Data[prod].Dm : Data[nrod].Dm;
				Strong = Data[prod].Dm > Data[nrod].Dm ? Data[prod].Strong : Data[nrod].Strong;
			}

			Data[nrod].Num = 0; //後ろの鉄筋を消す
			Data[prod].Pos[c.END] = Data[nrod].Pos[c.END];
			Data[prod].JointType[c.END] = Data[nrod].JointType[c.END];
			Data[prod].JointConstructionType[c.END] = Data[nrod].JointConstructionType[c.END];
			Data[prod].CouplerType[c.END] = Data[nrod].CouplerType[c.END];
			Data[prod].Link[c.END] = Data[nrod].Link[c.END];
			Data[prod].JointEnable[c.END] = Data[nrod].JointEnable[c.END];
			link_rod = GetRodIndex(Data[prod].Link[c.END]);
			if (link_rod != -1) Data[link_rod].Link[c.START] = Data[prod].Num;
			Data[prod].Sid[c.END] = Data[nrod].Sid[c.END];
			Data[prod].Dm = Dm;
			Data[prod].Strong = Strong;
			Data[prod].AncType[c.END] = Data[nrod].AncType[c.END];
			Data[prod].AncLen[c.END] = Data[nrod].AncLen[c.END];
			Data[prod].FreeJointType[c.END] = Data[nrod].FreeJointType[c.END];

			SetRodLength(prod);

			return true; //リンク削除に成功した場合は真を返す
		}

		//径違い強度違いの継手かどうかチェックする 同じ系統ならTRUE　異なればFALSE
		public bool CheckRodJointDmType(int index, int sid)
		{
			int linkrod;
			if (index < 0) return false;
			linkrod = GetRodIndex(Data[index].Link[sid]);
			if (linkrod == -1) return false;
			return (Data[index].Dm == Data[linkrod].Dm && Data[index].Strong == Data[linkrod].Strong);
		}

		//継手を削除したときの切り寸を割り出す
		public int CheckDelJointLength(int index_st, int index_end)
		{
			const double PI = Math.PI;
			double D; //ダボ径
			double dabo_len, len;
			int hataraki;
			int DmIndex, Dm = Data[index_st].Dm, DmStrong;
			RodNameList RNL = new RodNameList();

			if (Data[index_st].Dm == Data[index_st].Dm)
			{
				Dm = Data[index_st].Dm;
				DmStrong = Data[index_st].Strong >= Data[index_end].Strong ? Data[index_st].Strong : Data[index_end].Strong;
			}
			else
			{
				Dm = Data[index_st].Dm >= Data[index_end].Dm ? Data[index_st].Dm : Data[index_end].Dm;
				DmStrong = Data[index_st].Dm >= Data[index_end].Dm ? Data[index_st].Strong : Data[index_end].Strong;
			}

			DmIndex = RNL.GetRodIndex(Dm);
			D = (double)((_CGirSpec.GetDaboInside(DmIndex, DmStrong) * 1.2) * Dm);
			dabo_len = D / 2 + Dm - ((D + Dm) * PI) / 4.0;

			hataraki = Data[index_end].Pos[c.END] - Data[index_st].Pos[c.START];
			len = (double)(hataraki);
			//アンカー
			int AncNobi = _CGirSpec.GetOEMAnchorNobi(DmIndex, DmStrong);
			if (Data[index_st].AncType[c.START] == AncTypes.DownAnchor || Data[index_st].AncType[c.START] == AncTypes.UpAnchor ||
				Data[index_st].AncType[c.START] == AncTypes.DownAncHook || Data[index_st].AncType[c.START] == AncTypes.UpAncHook) len += Data[index_st].AncLen[c.START] - AncNobi;
			if (Data[index_end].AncType[c.END] == AncTypes.DownAnchor || Data[index_end].AncType[c.END] == AncTypes.UpAnchor ||
				Data[index_end].AncType[c.END] == AncTypes.DownAncHook || Data[index_end].AncType[c.END] == AncTypes.UpAncHook) len += Data[index_end].AncLen[c.END] - AncNobi;
			//フック
			D = (double)(_CGirSpec.GetDaboTanbu(DmIndex, DmStrong) * 1.2 * Dm);
			dabo_len = (D / 2.0 + Dm) - ((D + Dm) * PI / 2.0);
			int yotyou = _CGirSpec.GetMage180(DmIndex, DmStrong) * Dm;
			if (Data[index_st].AncType[c.START] == AncTypes.DownHook || Data[index_st].AncType[c.START] == AncTypes.UpHook ||
				Data[index_st].AncType[c.START] == AncTypes.DownAncHook || Data[index_st].AncType[c.START] == AncTypes.UpAncHook) len += Data[index_st].AncLen[c.START] + yotyou - dabo_len;
			if (Data[index_end].AncType[c.END] == AncTypes.DownHook || Data[index_end].AncType[c.END] == AncTypes.UpHook ||
				Data[index_end].AncType[c.END] == AncTypes.DownAncHook || Data[index_end].AncType[c.END] == AncTypes.UpAncHook) len += Data[index_end].AncLen[c.END] + yotyou - dabo_len;



			//Ｔヘッドバー
			if (Data[index_st].AncType[c.START] == AncTypes.THead) len += Dm * 1.5;
			if (Data[index_end].AncType[c.END] == AncTypes.THead) len += Dm * 1.5;

			return (int)(len + 0.5);
		}


		//継手の位置を移動する
		public bool RodJointMove(int index, int sid, int offset)
		{
			int linkrod;
			int rd_p = 0, rd_s = 0;
			if (Data[index].Num <= 0) return false;
			linkrod = GetRodLinkRodIndex(index, sid);
			if (linkrod < 0) return false;

			if (sid == c.START) { rd_p = linkrod; rd_s = index; }
			if (sid == c.END) { rd_p = index; rd_s = linkrod; }

			Data[rd_p].Pos[c.END] += offset;
			Data[rd_s].Pos[c.START] += offset;
			SetRodLength(rd_p);
			SetRodLength(rd_s);

			return true;
		}


		public bool GetRodIsSidFree100(int index)
		{
			int sid;
			for (sid = c.START; sid <= c.END; sid++)
			{
				if (GetRodLinkRodIndex(index, sid) != -1) return false;
				if (GetRodAncType(index, sid) == AncTypes.DownAnchor) return false;
				if (GetRodAncType(index, sid) == AncTypes.UpAnchor) return false;
				if (GetRodAncType(index, sid) == AncTypes.DownAncHook) return false;
				if (GetRodAncType(index, sid) == AncTypes.UpAncHook) return false;
			}
			if ((GetRodAncType(index, c.START) == AncTypes.Plate || GetRodAncType(index, c.START) == AncTypes.THead) &&
				(GetRodAncType(index, c.END) == AncTypes.Plate || GetRodAncType(index, c.END) == AncTypes.THead)) return false;

			return true;
		}

		//端部がフリーならTRUE
		public bool GetRodIsSidFree(int index, int sid)
		{
			if (GetRodLinkRodIndex(index, sid) != -1) return false;
			if (GetRodAncType(index, sid) != 0) return false;

			return true;
		}


		public void SetRodJointType(int index, int sid, int JointType)
		{
			int linkrod;
			int rd_p = 0, rd_s = 0;
			if (Data[index].Num <= 0) return;
			linkrod = GetRodLinkRodIndex(index, sid);
			if (linkrod < 0) return;
			if (Data[index].JointType[sid] == JointType) return;

			if (sid == c.START) { rd_p = linkrod; rd_s = index; }
			if (sid == c.END) { rd_p = index; rd_s = linkrod; }

			Data[rd_p].JointType[c.END] = JointType;
			Data[rd_s].JointType[c.START] = JointType;

			CreateRodLink(Data[rd_p].Num, Data[rd_s].Num, JointType);
		}

		public void SetRodJointType(int index, int sid, int JointType, CouplerType CouplerType)
		{
			int linkrod;
			int rd_p = 0, rd_s = 0;
			if (Data[index].Num <= 0) return;
			linkrod = GetRodLinkRodIndex(index, sid);
			if (linkrod < 0) return;

			if (sid == c.START) { rd_p = linkrod; rd_s = index; }
			if (sid == c.END) { rd_p = index; rd_s = linkrod; }

			Data[rd_p].JointType[c.END] = JointType;
			Data[rd_s].JointType[c.START] = JointType;
			Data[rd_p].CouplerType[c.END] = CouplerType;
			Data[rd_s].CouplerType[c.START] = CouplerType;

			CreateRodLink(Data[rd_p].Num, Data[rd_s].Num, JointType);
		}


		//++カプラータイプをセットする
		public void SetCouplerType(int index, int sid, CouplerType CouplerType)
		{
			Data[index].CouplerType[sid] = CouplerType;
		}

		//++ vIndexをセットする //この機能は自動制御で呼び出したほうが安全//手動は危険
		public void SetRodVIndex(int index, int vIndex)
		{
			Data[index].v_Index = vIndex;
		}

		//継手の追加
		public int AddRodJoint(int index, int sid, int offset)
		{
			int RodNum, NewRodNum, n_index;
			float[] ListPos = new float[2];
			int pos = 0;
			CouplerType CouplerType;

			RodNum = Data[index].Num;

			//新しい鉄筋を用意する
			ListPos[c.X] = Data[index].ListPos[c.X];
			ListPos[c.Y] = Data[index].ListPos[c.Y];
			NewRodNum = CreateRod(Data[index].Level, Data[index].v_Index, Data[index].Dm, Data[index].Strong, Data[index].Cat, Data[index].Pos[c.START], Data[index].Pos[c.END],
				Data[index].Sid[c.START], Data[index].Sid[c.END], Data[index].IsPrimary, Data[index].SpanNum, ListPos);
			n_index = GetRodIndex(NewRodNum);
			Copy(n_index, index);
			Data[n_index].Num = NewRodNum; //一意の鉄筋番号はここで補間する

			Data[n_index].ConstructionSection = Data[index].ConstructionSection;

			if (Data[n_index].Link[c.END] > 0)
			{ //もともとあったリンク情報を新しい鉄筋に継承する
				int ind;
				ind = GetRodIndex(Data[n_index].Link[c.END]); //リンクしていた鉄筋のインデックス
				Data[ind].Link[c.START] = NewRodNum;
				Data[n_index].JointEnable[c.START] = Data[ind].JointEnable[c.START];
			}

			if (Data[n_index].JointEnable[c.START] == false && Data[index].JointEnable[c.END] == false)
			{
				Data[index].JointEnable[c.END] = true;
			}

			//継手になる端部のアンカータイプをクリアする
			Data[index].AncType[c.END] = 0; Data[index].AncLen[c.END] = 0;
			Data[n_index].AncType[c.START] = 0; Data[n_index].AncLen[c.START] = 0;

			//新しい継ぎ手
			if (sid == c.START) pos = Data[index].Pos[c.START] + offset;
			if (sid == c.END) pos = Data[index].Pos[c.END] - offset;
			Data[index].Pos[c.END] = pos; //位置をセットする
			CreateRodLink(RodNum, NewRodNum, -1);

			//カプラタイプのセット
			CouplerType = Data[index].CouplerType[c.START];
			Data[index].CouplerType[c.END] = CouplerType;
			Data[n_index].CouplerType[c.START] = CouplerType;

			return n_index;
		}

		//継手を削除する
		public void UnLinkRodJointAtOperation(int index, int sid)
		{
			int prod, nrod;

			if (Data[index].Num <= 0) return;
			if (Data[index].Link[sid] <= 0) return;

			if (sid == c.START)
			{
				prod = GetRodIndex(Data[index].Link[sid]);
				nrod = index;
			}
			else
			{ //c.END
				prod = index;
				nrod = GetRodIndex(Data[index].Link[sid]);
			}
			if (prod == -1 || nrod == -1) return; //リンクが成立しない場合は処理を行わない

			Data[prod].JointType[c.END] = 0;
			Data[prod].JointConstructionType[c.END] = JointConstructionTypes.Normal;
			Data[prod].Link[c.END] = 0;
			Data[nrod].JointType[c.START] = 0;
			Data[nrod].JointConstructionType[c.START] = JointConstructionTypes.Normal;
			Data[nrod].Link[c.START] = 0;

		}

		//++鉄筋径をセットする
		public void SetRodDm(int index, int Dm)
		{
			if (index < 0) return;
			Data[index].Dm = Dm;
		}

		//++鉄筋の強度タイプをセットする
		public void SetRodStrong(int index, int strong)
		{
			if (index < 0) return;
			Data[index].Strong = strong;
		}


		//++鉄筋を削除する
		public void DeleteRodAtOperation(int index)
		{
			if (Data[index].Link[c.START] > 0 || Data[index].Link[c.END] > 0) return;
			Data[index].Num = 0;
		}

		//レベルの最大数を得る
		public int GetLevelMax(int start,int end)
		{
			int LevelMax, lv;

			LevelMax = 0;
			for (int rod = start; rod <= end; rod++)
			{
				lv = Data[rod].Level;
				if (LevelMax < lv) LevelMax = lv;
			}
			return (LevelMax + 1);
		}

		//継手の従属先の決定
		public void InitJointEnabel(int Side)
		{
			int OtherSide = Side == c.START ? c.END : c.START;

			List<DataArray> Targets = Data.FindAll(r => r.Num != 0 && r.Link[Side] != -1);

			foreach (DataArray rod in Targets)
			{
				int index = GetRodIndex(rod.Link[Side]);
				if (index != -1)
				{
					DataArray link_rod = Data[index];
					if (link_rod.Link[OtherSide] == rod.Num)
					{
						rod.JointEnable[Side] = true;
						link_rod.JointEnable[OtherSide] = false;
					}
					else
					{
						throw new AtsException("継手の相互リンクに異常。");
					}
				}
				else
				{
					rod.JointEnable[Side] = false;
				}
			}
		}


		#endregion RodOperation メソッド
		//------------------------------------------------------------------------------------------------------------------------

		//------------------------------------------------------------------------------------------------------------------------
		#region 鉄筋のファイル操作

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 鉄筋データをセーブする
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool SaveRodData(string Filename)
		{
			DataWrite DW = new DataWrite();
			int rod, rodmax, count;

			if (DW.Open(Filename) == false) return false;


			for (rod = 0, rodmax = 0; rod < DataMax; rod++)
			{ //実在する鉄筋の数を得る
				if (Data[rod].Num <= 0) continue;
				rodmax++;
			}

			const int RodVersion = 2;

			DW.dString("::GirRodData format Version 2.00 ::"); DW.dEnter();
			DW.dWrite("FormatVersion", RodVersion, 5);
			DW.dEnter();
			DW.dWrite("LastComputeTime", LastComputeTime, 30); DW.dEnter();
			DW.dWrite("RodMax", rodmax, 5);
			DW.dWrite("ExistLevel", info.EixstLevelCount, 5);
			DW.dEnter();
			for (rod = 0, count = 0; rod < DataMax; rod++)
			{
				if (Data[rod].Num <= 0) continue;
				DW.dString("+++");
				DW.dWrite("No.", count++, 5);
				DW.dWrite("RodNum", Data[rod].Num, 5);
				DW.dString("+++\n");

				DW.dString(" ");
				DW.dWrite("SpanNum", Data[rod].SpanNum, 3);
				DW.dWrite("PositionStart", Data[rod].Pos[c.START], 7);
				DW.dWrite("PositionEnd", Data[rod].Pos[c.END], 7);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("JointTypeStart", Data[rod].JointType[c.START], 3);
				DW.dWrite("JointTypeEnd", Data[rod].JointType[c.END], 3);
				DW.dWrite("JointConstructionTypeStart", (int)Data[rod].JointConstructionType[c.START], 3);
				DW.dWrite("JointConstructionTypeEnd", (int)Data[rod].JointConstructionType[c.END], 3);

				DW.dWrite("FreeJointTypeStart", (int)Data[rod].FreeJointType[c.START], 3);
				DW.dWrite("FreeJointTypeEnd", (int)Data[rod].FreeJointType[c.END], 3);
				DW.dWrite("CouplerTypeStart", (int)Data[rod].CouplerType[c.START], 3);
				DW.dWrite("CouplerTypeEnd", (int)Data[rod].CouplerType[c.END], 3);
				DW.dWrite("JointEnableStart", Data[rod].JointEnable[c.START], 3);
				DW.dWrite("JointEnableEnd", Data[rod].JointEnable[c.END], 3);
				DW.dWrite("LinkStart", Data[rod].Link[c.START], 5);
				DW.dWrite("LinkEnd", Data[rod].Link[c.END], 5);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("SpanSidPosStart", Data[rod].Sid[c.START], 3);
				DW.dWrite("SpanSidPosEnd", Data[rod].Sid[c.END], 3);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("Dm", Data[rod].Dm, 3);
				DW.dWrite("Cat", (int)Data[rod].Cat, 3);
				DW.dWrite("Strong", Data[rod].Strong, 3);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("Level", Data[rod].Level, 3);
				DW.dWrite("VIndex", Data[rod].v_Index, 3);
				DW.dWrite("IsPrimary", Data[rod].IsPrimary ? 1 : 0, 3);
				DW.dWrite("ListPosStart", Data[rod].ListPos[c.START], 10);
				DW.dWrite("ListPosEnd", Data[rod].ListPos[c.END], 10);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("AncTypeStart", (int)Data[rod].AncType[c.START], 3);
				DW.dWrite("AncTypeEnd", (int)Data[rod].AncType[c.END], 3);
				DW.dWrite("AncLenStart", Data[rod].AncLen[c.START], 3);
				DW.dWrite("AncLenEnd", Data[rod].AncLen[c.END], 3);
				DW.dEnter();

				DW.dString(" ");
				DW.dWrite("Width", Data[rod].Width, 10);
				DW.dWrite("Length", Data[rod].Length, 10);
				DW.dWrite("DispWidth", Data[rod].DispWidth ? 1 : 0, 5);
				DW.dEnter();
				DW.dWrite("BoolModify", Data[rod].bModify? 1 : 0, 5);
				DW.dEnter();
				DW.dWrite("ConstructionSection", Data[rod].ConstructionSection, 3);
				DW.dEnter();
				DW.dWrite("NejiZairai", (int)Data[rod].NejiZairai, 3);
				DW.dEnter();


			}
			DW.Close();
			return true;
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 鉄筋データの読み込み
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool LoadRodData(string Filename)
		{
			DataRead DR = new DataRead();
			string Name, str;
			int num; float fnum;
			int rod = 0;

			if (DR.Open(Filename) == false) return false;

			int RodVersion = 0;

			while (DR.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "LastComputeTime") LastComputeTime = str;
				if (Name == "FormatVersion") RodVersion = num;

				if (Name == "RodMax") for (int i = 0; i < num; i++) AddNewDataArray();
				if (Name == "ExistLevel") info.EixstLevelCount = num;

				if (Name == "No.") rod = num;
				if (Name == "RodNum") Data[rod].Num = num;
				if (Name == "SpanNum") Data[rod].SpanNum = num;
				if (Name == "PositionStart") Data[rod].Pos[c.START] = num;
				if (Name == "PositionEnd") Data[rod].Pos[c.END] = num;
				if (Name == "JointTypeStart") Data[rod].JointType[c.START] = num;
				if (Name == "JointTypeEnd") Data[rod].JointType[c.END] = num;
				if (Name == "JointConstructionTypeStart") Data[rod].JointConstructionType[c.START] = (JointConstructionTypes)num;
				if (Name == "JointConstructionTypeEnd") Data[rod].JointConstructionType[c.END] = (JointConstructionTypes)num;
				if (Name == "FreeJointTypeStart") Data[rod].FreeJointType[c.START] = (JointType)num;
				if (Name == "FreeJointTypeEnd") Data[rod].FreeJointType[c.END] = (JointType)num;
				if (Name == "JointEnableStart") Data[rod].JointEnable[c.START] = num != 0;
				if (Name == "JointEnableEnd") Data[rod].JointEnable[c.END] = num != 0;
	
				if (Name == "CouplerTypeStart") Data[rod].CouplerType[c.START] = (CouplerType)num;
				if (Name == "CouplerTypeEnd") Data[rod].CouplerType[c.END] = (CouplerType)num;

				if (Name == "LinkStart") Data[rod].Link[c.START] = num;
				if (Name == "LinkEnd") Data[rod].Link[c.END] = num;
				if (Name == "SpanSidPosStart") Data[rod].Sid[c.START] = num;
				if (Name == "SpanSidPosEnd") Data[rod].Sid[c.END] = num;
				if (Name == "Dm") Data[rod].Dm = num;
				if (Name == "Cat") Data[rod].Cat = (RodCategorys)num;
				if (Name == "Strong") Data[rod].Strong = num;
				if (Name == "Level") Data[rod].Level = num;
				if (Name == "VIndex") Data[rod].v_Index = num;
				if (Name == "IsPrimary") Data[rod].IsPrimary = num != 0;
				if (Name == "ListPosStart") Data[rod].ListPos[c.START] = fnum;
				if (Name == "ListPosEnd") Data[rod].ListPos[c.END] = fnum;
				if (Name == "AncTypeStart") Data[rod].AncType[c.START] = (AncTypes)num;
				if (Name == "AncTypeEnd") Data[rod].AncType[c.END] = (AncTypes)num;
				if (Name == "AncLenStart") Data[rod].AncLen[c.START] = num;
				if (Name == "AncLenEnd") Data[rod].AncLen[c.END] = num;
				if (Name == "Width") Data[rod].Width = num;
				if (Name == "Length") Data[rod].Length = num;
				if (Name == "DispWidth") Data[rod].DispWidth = num != 0;
				if (Name == "BoolModify") Data[rod].bModify = num != 0;
				if (Name == "ConstructionSection") Data[rod].ConstructionSection = num;
				if (Name == "NejiZairai") Data[rod].NejiZairai = (NejiZairais)num;
			}

			DR.Close();

			if (RodVersion < 2) InitJointEnabel(c.END);

			return true;
		}

		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// ロードの前に鉄筋のデータ数をファイルから得る
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public int GetRodMax_FromFile(string Filename)
		{
			int RodMax = -1;
			DataRead DR = new DataRead();
			string Name, str;
			int num; float fnum;

			if (DR.Open(Filename) == false) return -1;


			while (DR.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "RodMax")
				{
					RodMax = num;
					break;
				}
			}

			DR.Close();

			return RodMax;
		}


		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 鉄筋のタイムスタンプの文字列を得る
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public string GetRodTime_FromFile(string Filename)
		{
			DataRead DR = new DataRead();
			string Name, str;
			int num; float fnum;

			if (DR.Open(Filename) == false) return "";


			while (DR.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "LastComputeTime")
				{
					LastComputeTime = str;
					break;
				}
			}

			DR.Close();

			return LastComputeTime;
		}


		////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 鉄筋の情報を追加で読み込む
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool AppendLoadRodData(string Filename)
		{
			DataRead DR = new DataRead();
			string Name, str;
			int num; float fnum;
			int rod = 0, base_rod = 0;

			if (DR.Open(Filename) == false) return false;

			int RodVersion = 0;

			base_rod = DataMax;

			while (DR.dRead(out Name, out str, out num, out fnum))
			{
				if (Name == "RodMax")
				{
					for (int i = 0; i < num; i++) AddNewDataArray();
				}
				if (Name == "ExistLevel") info.EixstLevelCount = num;
				if (Name == "FormatVersion") RodVersion = num;

				if (Name == "No.") rod = base_rod + num;
				if (Name == "RodNum") Data[rod].Num = num;
				if (Name == "SpanNum") Data[rod].SpanNum = num;
				if (Name == "PositionStart") Data[rod].Pos[c.START] = num;
				if (Name == "PositionEnd") Data[rod].Pos[c.END] = num;
				if (Name == "JointTypeStart") Data[rod].JointType[c.START] = num;
				if (Name == "JointTypeEnd") Data[rod].JointType[c.END] = num;
				if (Name == "JointConstructionTypeStart") Data[rod].JointConstructionType[c.START] = (JointConstructionTypes)num;
				if (Name == "JointConstructionTypeEnd") Data[rod].JointConstructionType[c.END] = (JointConstructionTypes)num;
				if (Name == "CouplerTypeStart") Data[rod].CouplerType[c.START] = (CouplerType)num;
				if (Name == "CouplerTypeEnd") Data[rod].CouplerType[c.END] = (CouplerType)num;
				if (Name == "FreeJointTypeStart") Data[rod].FreeJointType[c.START] = (JointType)num;
				if (Name == "FreeJointTypeEnd") Data[rod].FreeJointType[c.END] = (JointType)num;
				if (Name == "JointEnableStart") Data[rod].JointEnable[c.START] = num != 0;
				if (Name == "JointEnableEnd") Data[rod].JointEnable[c.END] = num != 0;

				if (Name == "LinkStart") Data[rod].Link[c.START] = num;
				if (Name == "LinkEnd") Data[rod].Link[c.END] = num;
				if (Name == "SpanSidPosStart") Data[rod].Sid[c.START] = num;
				if (Name == "SpanSidPosEnd") Data[rod].Sid[c.END] = num;
				if (Name == "Dm") Data[rod].Dm = num;
				if (Name == "Cat") Data[rod].Cat = (RodCategorys)num;
				if (Name == "Strong") Data[rod].Strong = num;
				if (Name == "Level") Data[rod].Level = num;
				if (Name == "VIndex") Data[rod].v_Index = num;
				if (Name == "IsPrimary") Data[rod].IsPrimary = num != 0;
				if (Name == "ListPosStart") Data[rod].ListPos[c.START] = fnum;
				if (Name == "ListPosEnd") Data[rod].ListPos[c.END] = fnum;
				if (Name == "AncTypeStart") Data[rod].AncType[c.START] = (AncTypes)num;
				if (Name == "AncTypeEnd") Data[rod].AncType[c.END] = (AncTypes)num;
				if (Name == "AncLenStart") Data[rod].AncLen[c.START] = num;
				if (Name == "AncLenEnd") Data[rod].AncLen[c.END] = num;
				if (Name == "Width") Data[rod].Width = num;
				if (Name == "Length") Data[rod].Length = num;
				if (Name == "DispWidth") Data[rod].DispWidth = num != 0;
				if (Name == "BoolModify") Data[rod].bModify = num != 0;
				if (Name == "ConstructionSection") Data[rod].ConstructionSection = num;
				if (Name == "NejiZairai") Data[rod].NejiZairai = (NejiZairais)num;
			}

			DR.Close();

			return true;
		}


		#endregion 鉄筋のファイル操作　終わり
		//------------------------------------------------------------------------------------------------------------------------

		//------------------------------------------------------------------------------------------------------------------------
		#region

		public void DeleteShortSpanJoint()
		{
			int tmpRange = _CGirSpec.Joint.SpanJointLimit;

			var headerlists = Data.FindAll(r => r.Link[c.START] <= 0);

			foreach (var header in headerlists)
			{
				var list = new List<DataArray>();
				list = GetLink(header, list);

				var start = list.First();
				var end = list.Last();

				var p1 = start.Pos[c.START];
				var p2 = end.Pos[c.END];

				if (p2 - p1 < tmpRange)
				{

					//径違いがない
					if (list.Exists(r => r.Dm != list[0].Dm || r.Strong != list[0].Strong) == false)
					{
						var rod = list[0];
						var index = Data.IndexOf(rod);
						while (DeleteRodJoint(index, c.END))
						{
						}
					}
				}
			}

		}

		private List<DataArray> GetLink(DataArray rod, List<DataArray> list)
		{
			list.Add(rod);
			if (rod.Link[c.END] <= 0)
			{
				return list;
			}
			else
			{
				var newrod = Data.Find(r => r.Num == rod.Link[c.END]);
				if (newrod != null)
				{
					return GetLink(newrod, list);
				}
				else
				{
					return list;
				}
			}

		}


		#endregion
		//------------------------------------------------------------------------------------------------------------------------




		#region データ変更イベント

		/// <summary>
		/// データ変更イベント
		/// </summary>
		/// <param name="rod"></param>
		/// <param name="e"></param>
		private void RodData_ValueChanged_int(GirRod.DataArray rod, GirRod.DataArray.ChArgs<int> e)
		{
			if (ValueChanged_int != null)
				ValueChanged_int(this,
					new ChValueArgs <int>{
						Rod = rod,
						VariableType = e.VariableType,
						SideType = e.SideType,
						OldValue = e.OldValue,
						NewValue = e.NewValue
					});

			//鉄筋操作イベント 後で何かに使えるかもしれないので残しておく。

			#region 封印中
			//CSumJoint.ChangeRodValue(rod, e.VariableType, e.SideType, e.OldValue, e.NewValue);
			#endregion 
		}

		private void NewData_ValueChanged_bool(GirRod.DataArray rod, GirRod.DataArray.ChArgs<bool> e)
		{
			if (ValueChanged_bool != null)
				ValueChanged_bool(this,
					new ChValueArgs<bool>
					{
						Rod = rod,
						VariableType = e.VariableType,
						SideType = e.SideType,
						OldValue = e.OldValue,
						NewValue = e.NewValue
					});

		}

		private void NewData_ValueChanged_JointType(GirRod.DataArray rod, GirRod.DataArray.ChArgs<JointType> e)
		{
			if (ValueChanged_JointType != null)
				ValueChanged_JointType(this,
					new ChValueArgs<JointType>
					{
						Rod = rod,
						VariableType = e.VariableType,
						SideType = e.SideType,
						OldValue = e.OldValue,
						NewValue = e.NewValue
					});
		}

		private void NewData_ValueChanged_CouplerType(GirRod.DataArray rod, GirRod.DataArray.ChArgs<CouplerType> e)
		{
			if (ValueChanged_CouplerType != null)
				ValueChanged_CouplerType(this,
					new ChValueArgs<CouplerType>
					{
						Rod = rod,
						VariableType = e.VariableType,
						SideType = e.SideType,
						OldValue = e.OldValue,
						NewValue = e.NewValue
					});

		}




		public class ChValueArgs<T> : EventArgs
		{
			public GirRod.DataArray Rod;
			public ChVariableTypes VariableType;
			public ChSideTypes SideType;
			public T OldValue;
			public T NewValue;
		}

		public delegate void ValueChangeEventHandler<T>(GirRod sender, ChValueArgs<T> e);
		public event ValueChangeEventHandler<int> ValueChanged_int = null;
		public event ValueChangeEventHandler<bool> ValueChanged_bool = null;
		public event ValueChangeEventHandler<JointType> ValueChanged_JointType = null;
		public event ValueChangeEventHandler<CouplerType> ValueChanged_CouplerType = null;

		#endregion


		//------------------------------------------------------------------------------------------------------------------------
		#region UnDo関連

		private List<DataArray>[] _UndoData = new List<DataArray>[5];
		private int _UndoCount;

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
			_UndoCount=0;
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
			data1.Num = data2.Num;
			data1.SpanNum = data2.SpanNum;
			for (int i = 0; i < 2; i++)
			{
				data1.Pos[i] = data2.Pos[i];
				data1.JointType[i] = data2.JointType[i];
				data1.JointConstructionType[i] = data2.JointConstructionType[i];
				data1.FreeJointType[i] = data2.FreeJointType[i];
				data1.CouplerType[i] = data2.CouplerType[i];
				data1.Link[i] = data2.Link[i];
				data1.Sid[i] = data2.Sid[i];
				data1.JointEnable[i] = data2.JointEnable[i];

				data1.ListPos[i] = data2.ListPos[i];
				data1.AncType[i] = data2.AncType[i];
				data1.AncLen[i] = data2.AncLen[i];
			}
			data1.Dm = data2.Dm;
			data1.Cat = data2.Cat;
			data1.Strong = data2.Strong;
			data1.Level = data2.Level;
			data1.v_Index = data2.v_Index;
			data1.IsPrimary = data2.IsPrimary;

			data1.Width = data2.Width;
			data1.Length = data2.Length;
			data1.DispWidth = data2.DispWidth;
			data1.bModify = data2.bModify;
			data1.ConstructionSection = data2.ConstructionSection;
			data1.NejiZairai = data2.NejiZairai;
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

	public class MyVariable<T>
	{
		public class MyArgs : EventArgs
		{
			public T OldValue;
			public T NewValue;
			public int element_num;
		}
		public delegate void ValueChangedEventHandler(MyVariable<T> sender, MyArgs e);
		public event ValueChangedEventHandler ValueChanged = null;

		/// <summary>
		/// コンストラクタ
		/// </summary>
		/// <param name="element"></param>
		public MyVariable(int element)
		{
			_value = new T[element];
		}

		/// <summary>
		/// インデクサ
		/// </summary>
		public T this[int index]
		{
			get
			{
				return _value[index];
			}
			set
			{
				T old = _value[index];
				_value[index] = value;
				if (ValueChanged != null) ValueChanged(this, new MyArgs { OldValue = old, NewValue = value, element_num = index });
			}

		}

		/// <summary>
		/// データの配列
		/// </summary>
		private T[] _value;

	}


}
