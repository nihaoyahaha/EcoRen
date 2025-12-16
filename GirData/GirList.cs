using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ATSCommon;
using DataReadWrite;

//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
// 梁のデータクラス
//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
//////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
namespace GirData
{
    public enum StirrupLoPer4Types { LoPer4 = 0, Specification = 1 }
    public enum ListUseTeityakuTypes { Spec1 = 0, Spec2 = 1 }
    public enum GirListUtitugis { Disable = 0, Unification = 1, Separately = 2 } //Disable:打継なし /Unification:断面統一 /Separately:断面ごと
    public enum CenterTopCutOffTypes { Length = 0, d = 1, mm = 2 } //Length:切り寸 d:余長 mm:余長指定長さ

    // 0:大梁 1:小梁 2:キャンティ大梁 3:基礎大梁 4:基礎小梁 5:基礎キャンティ 6:キャンティ小梁 7:基礎キャンティ小梁
    public enum GirTypes { G = 0, B = 1, CG = 2, FG = 3, FB = 4, FCG = 5, CB = 6, FCB = 7 }

    /// <summary>
    /// 梁のリストのデータクラス
    /// </summary>
    public class GirList
    {
        private const int _iUndoMax = 5;
        private DataArray[] _UndoData;
        //-----------------------------------------------------------------------------------------------------------------
        /// <summary>
        /// コンストラクタ
        /// </summary>
        /// <param name="datamax">リストのデータの配列数</param>
        //-----------------------------------------------------------------------------------------------------------------
        public GirList()
        {
            Data = new List<DataArray>();
            _UndoData = new DataArray[5];
            for (int i = 0; i < 5; i++) _UndoData[i] = new DataArray();
        }

        /// <summary>
        /// データアクセスのためのインデクサ
        /// </summary>
        /// <param name="index">インデックス</param>
        public DataArray this[int index]
        {
            get
            {
                return Data[index];
            }
        }

        //☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆
        //★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★
        #region リストのデータ

        public int DataMax //リストの最大数
        {
            get { return Data.Count; }
        }
        //-----------------------------------------------------------------------------------------------------------------
        /// <summary>
        /// データ配列用のクラス
        /// </summary>
        //-----------------------------------------------------------------------------------------------------------------
        public List<DataArray> Data;
        public class DataArray
        {
            /// <summary>
            /// コンストラクタ
            /// </summary>
            public DataArray()
            {
                sideorder = new short[3];
                sideorder_list = new string[3] { "", "", "" };

                Side = new SideBase[3];
                for (int i = 0; i < 3; i++) Side[i] = new SideBase();
            }

            //----------------------------------------------------------------------------------------------------
            #region データ部分
            public short state; // 0:通常 -1:削除
            public string flor;
            public string name;
            public GirTypes GirType; // 0:大梁 1:小梁 2:キャンティ大梁 3:基礎大梁 4:基礎小梁 5:基礎キャンティ 6:キャンティ小梁 7:基礎キャンティ小梁
            public short stirrup;
            public short captay;
            public short[] sideorder;
            public string[] sideorder_list;
            public short Tsuriage;
            public ListUseTeityakuTypes TeityakuType;

            public GirListUtitugis GirListUtitugi = GirListUtitugis.Disable;

            public class CenterTopCutOffBase //カットオフ センタートップ
            {
                public bool Enable = false;
                public bool bUnification = true; //統一
                public CenterTopCutOffTypes CutOffType = CenterTopCutOffTypes.Length;
                public int[,] Value = new int[2, 2]; // 上/下：１段/宙吊り
                public int ValueUwaPri
                {
                    get
                    {
                        return Value[c.UWA, c.PRI];
                    }
                    set
                    {
                        Value[c.UWA, c.PRI] = value;
                    }
                }
                public int ValueUwaSec
                {
                    get
                    {
                        return Value[c.UWA, c.SEC];
                    }
                    set
                    {
                        Value[c.UWA, c.SEC] = value;
                    }
                }
                public int ValueShitaPri
                {
                    get
                    {
                        return Value[c.SHITA, c.PRI];
                    }
                    set
                    {
                        Value[c.SHITA, c.PRI] = value;
                    }
                }
                public int ValueShitaSec
                {
                    get
                    {
                        return Value[c.SHITA, c.SEC];
                    }
                    set
                    {
                        Value[c.SHITA, c.SEC] = value;
                    }
                }
            }
            public CenterTopCutOffBase CenterTopCutOff = new CenterTopCutOffBase();

			public GirSpec.NejiZairaiClass CNejiZairai = new GirSpec.NejiZairaiClass();

			public bool bEtcList = false;
			public int EtcListID = -1;

            public SideBase[] Side;
            public class SideBase
            {
                //---------------------------------------------------------------------
                /// <summary>
                /// コンストラクタ
                /// </summary>
                public SideBase()
                {
                    Rod = new RodBase[c.GIR_LIST_RODMAX];
                    for (int i = 0; i < c.GIR_LIST_RODMAX; i++) Rod[i] = new RodBase();
                    Nakago = new NakagoHabadomeBase[c.GIR_LIST_NAKAGO_MAX];
                    Habadome = new NakagoHabadomeBase[c.GIR_LIST_NAKAGO_MAX];
                    TsuriageVertical = new NakagoHabadomeBase[c.GIR_LIST_NAKAGO_MAX];
                    for (int i = 0; i < c.GIR_LIST_NAKAGO_MAX; i++)
                    {
                        Nakago[i] = new NakagoHabadomeBase();
                        Habadome[i] = new NakagoHabadomeBase();
                        TsuriageVertical[i] = new NakagoHabadomeBase();
                    }
                }
                //---------------------------------------------------------------------

                public short[] BodyWid = new short[2]; //梁の幅と背
                public short[] GridMax = new short[2]; //グリッドの数
                public short HanchiBase; //ハンチの距離の情報
                public short HanchiDist;
                public short CutOffBase; //カットオフ
                public short[,] CutOffLen = new short[2, 2]; // 上/下：１段/宙吊り
                public float[] GridWid = new float[c.GIR_LIST_GRID_WID]; //グリッドの横方向の幅のリスト :0は均等割り振り
                public float[] GridHi = new float[c.GIR_LIST_GRID_HI]; //グリッドの縦方向の高さのリスト :0は均等割り振り

                public short RodMax; //鉄筋の総本数
                public class RodBase
                {
                    public short[] Grid = new short[2]; //グリッドの位置
                    public short Dm;
                    public RodCategorys cat; // 1:上筋 2:下筋 3:腹筋 4:補助筋
                    public short st; // 1:D 2:S 3:H 4:U

                    public static void Copy(RodBase src, RodBase dec)
                    {
                        dec.Grid[0] = src.Grid[0];
                        dec.Grid[1] = src.Grid[1];
                        dec.Dm = src.Dm;
                        dec.st = src.st;
                        dec.cat = src.cat;
                    }
                }
                public RodBase[] Rod;

                public short NakagoMax;
                public short HabadomeMax;
                public int TsuriageVerticalMax;
                public class NakagoHabadomeBase
                {
                    public short[] rodlist = new short[4]; //経由する鉄筋番号
                    public short rodlistmax; //経由する鉄筋数
                    public short type; //形状
                    public short Dm; //径
                    public short Pitch; //ピッチ
                    public short strong; //強度 1:D 2:S 3:H 4:U
                }
                public NakagoHabadomeBase[] Nakago, Habadome, TsuriageVertical;

                public short StrDm;
                public short StrPitch;
                public short StrStrong;

                public class HaraBase
                {
                    public class TeityakuBase
                    {
                        public bool enable;
                        public short L1;
                        public short length;
                    }
                    public TeityakuBase Teityaku = new TeityakuBase();
                }
                public HaraBase Hara = new HaraBase();
                public class TruriageBase
                {
                    public short mode; //0:幅止めに順ずる 1:リストで指定
                    public short Strong;
                    public short Dm;
                    public short Pitch;
                }
                public TruriageBase Tsuriage = new TruriageBase();


                public class StirrupLoPer4Base
                {
                    public StirrupLoPer4Base()
                    {
                        LoPer4 = StirrupLoPer4Types.LoPer4;
                        Range = 0;
                    }

                    public StirrupLoPer4Types LoPer4; // Lo/4のタイプ
                    public int Range; // Lo/4が指定長さだった場合の面からの距離
                }
                public StirrupLoPer4Base StirrupLoPer4 = new StirrupLoPer4Base();

                public StirrupUtitugiPosition CUtitugi = new StirrupUtitugiPosition();

            }

            public string LastEditTime;
            #endregion
            //----------------------------------------------------------------------------------------------------

			public bool bUchitsugi
			{
				get
				{
					return stirrup == c.ROD_U180F || stirrup == c.ROD_U180T || captay == c.ROD_U180;
				}
			}

            //----------------------------------------------------------------------------------------------------
            #region public メソッド
            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            // public メソッド
            /// <summary>
            /// グリッドの縦の具体的な位置を得る(レベルの調整用)
            /// </summary>
            /// <param name="SidIndex">サイドのインデックス</param>
            /// <param name="poslist">位置のリスト</param>
            /// <param name="kaburi">かぶり</param>
            /// <returns></returns>
            public int GetGridVPosition(int SidIndex, out float[] poslist, int kaburi)
            {
                double Hight;
                int[] Dm = new int[2];

                poslist = new float[Side[SidIndex].GridMax[c.Y]];

                for (int i = 0; i < Side[SidIndex].RodMax; i++)
                {
                    if (Side[SidIndex].Rod[i].cat == RodCategorys.Uwa)
                    {
                        Dm[0] = Side[SidIndex].Rod[i].Dm; break;
                    }
                }
                for (int i = Side[SidIndex].RodMax - 1; i >= 0; i--)
                {
                    if (Side[SidIndex].Rod[i].cat == RodCategorys.Shita)
                    {
                        Dm[1] = Side[SidIndex].Rod[i].Dm; break;
                    }
                }
                Hight = Side[SidIndex].BodyWid[c.Y] - kaburi * 2 - Side[SidIndex].StrDm * 2 - (Dm[0] + Dm[1]) / 2.0;
                //幅が０指定のグリッドの実際の間隔を得る
                double zero, addhight;
                int co;
                co = Side[SidIndex].GridMax[c.Y] - 1;
                addhight = 0.0;
                for (int i = 0; i < Side[SidIndex].GridMax[c.Y] - 1; i++)
                {
                    addhight += Side[SidIndex].GridHi[i];
                    if (Side[SidIndex].GridHi[i] != 0) co--;
                }
                zero = (Hight - addhight) / co;

                addhight = kaburi + Side[SidIndex].StrDm + Dm[0] / 2.0;
                for (int i = 0; i < Side[SidIndex].GridMax[c.Y]; i++)
                {
                    poslist[i] = (float)addhight;
                    if (i < Side[SidIndex].GridMax[c.Y] - 1)
                    {
                        if (Side[SidIndex].GridHi[i] != 0) addhight += Side[SidIndex].GridHi[i];
                        else addhight += zero;
                    }
                }

                return Side[SidIndex].GridMax[c.Y];
            }


            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// グリッドの横の具体的な位置を得る(レベルの調整用)
            /// </summary>
            /// <param name="SidIndex">サイドのインデックス</param>
            /// <param name="poslist">位置のリスト</param>
            /// <param name="kaburi">かぶり</param>
            /// <returns></returns>
            public int GetGridHPosition(int SidIndex, out float[] poslist, int kaburi)
            {
                double Wid;
                int[] Dm = new int[2];

                poslist = new float[Side[SidIndex].GridMax[c.X]];

                //一段しかない場合
                if (Side[SidIndex].GridMax[c.X] == 1)
                {
                    poslist[0] = (float)(Side[SidIndex].BodyWid[c.X] / 2.0);
                    return Side[SidIndex].GridMax[c.X];
                }

                //上筋、下筋の径を得る。
                for (int i = 0; i < Side[SidIndex].RodMax; i++)
                {
                    if (Side[SidIndex].Rod[i].cat == RodCategorys.Uwa)
                    {
                        Dm[0] = Side[SidIndex].Rod[i].Dm; break;
                    }
                }
                for (int i = Side[SidIndex].RodMax - 1; i >= 0; i--)
                {
                    if (Side[SidIndex].Rod[i].cat == RodCategorys.Shita)
                    {
                        Dm[1] = Side[SidIndex].Rod[i].Dm; break;
                    }
                }
                Wid = Side[SidIndex].BodyWid[c.X] - kaburi * 2 - Side[SidIndex].StrDm * 2 - (Dm[0] + Dm[1]) / 2.0;

                //幅が０指定のグリッドの実際の間隔を得る
                double zero, addwid; int co;
                co = Side[SidIndex].GridMax[c.X] - 1;
                addwid = 0.0;
                for (int i = 0; i < Side[SidIndex].GridMax[c.X] - 1; i++)
                {
                    addwid += Side[SidIndex].GridWid[i];
                    if (Side[SidIndex].GridWid[i] != 0) co--;
                }
                zero = (Wid - addwid) / co;

                addwid = kaburi + Side[SidIndex].StrDm + (Dm[0] + Dm[1]) / 4.0;
                for (int i = 0; i < Side[SidIndex].GridMax[c.X]; i++)
                {
                    poslist[i] = (float)addwid;
                    if (i < Side[SidIndex].GridMax[c.X] - 1)
                    {
                        if (Side[SidIndex].GridWid[i] != 0) addwid += Side[SidIndex].GridWid[i];
                        else addwid += zero;
                    }
                }

                return Side[SidIndex].GridMax[c.X];
            }

            // ハンチ用
            public int GetGridHPosition_ForHaunch(int SidIndex, out float[] poslist, int kaburi)
            {
                double Wid;
                int[] Dm = new int[2];

                poslist = new float[Side[SidIndex].GridMax[c.X]];

                //一段しかない場合
                if (Side[SidIndex].GridMax[c.X] == 1)
                {
                    poslist[0] = (float)(Side[SidIndex].BodyWid[c.X] / 2.0);
                    return Side[SidIndex].GridMax[c.X];
                }

                //上筋、下筋の径を得る。
                for (int i = 0; i < Side[SidIndex].RodMax; i++)
                {
                    if (Side[SidIndex].Rod[i].cat == RodCategorys.Uwa)
                    {
                        Dm[0] = Side[SidIndex].Rod[i].Dm; break;
                    }
                }
                for (int i = Side[SidIndex].RodMax - 1; i >= 0; i--)
                {
                    if (Side[SidIndex].Rod[i].cat == RodCategorys.Shita)
                    {
                        Dm[1] = Side[SidIndex].Rod[i].Dm; break;
                    }
                }

                //Wid = Side[SidIndex].BodyWid[c.X] - kaburi * 2 - Side[SidIndex].StrDm * 2 - (Dm[0] + Dm[1]) / 2.0;
                Wid = GetBodyWid() - kaburi * 2 - Side[SidIndex].StrDm * 2 - (Dm[0] + Dm[1]) / 2.0;

                //幅が０指定のグリッドの実際の間隔を得る
                double zero, addwid; int co;
                co = Side[SidIndex].GridMax[c.X] - 1;
                addwid = 0.0;
                for (int i = 0; i < Side[SidIndex].GridMax[c.X] - 1; i++)
                {
                    addwid += Side[SidIndex].GridWid[i];
                    if (Side[SidIndex].GridWid[i] != 0) co--;
                }
                zero = (Wid - addwid) / co;

                addwid = kaburi + Side[SidIndex].StrDm + (Dm[0] + Dm[1]) / 4.0;
                for (int i = 0; i < Side[SidIndex].GridMax[c.X]; i++)
                {
                    poslist[i] = (float)addwid;
                    if (i < Side[SidIndex].GridMax[c.X] - 1)
                    {
                        if (Side[SidIndex].GridWid[i] != 0) addwid += Side[SidIndex].GridWid[i];
                        else addwid += zero;
                    }
                }

                return Side[SidIndex].GridMax[c.X];
            }


            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 鉄筋の本数情報
            /// </summary>
            /// <param name="SidIndex">サイドインデックス</param>
            /// <param name="Uwa">ATSCommon.RodInformation[3]</param>
            /// <param name="Shita">ATSCommon.RodInformation[3]</param>
            /// <param name="Hara">ATSCommon.RodInformation[3]</param>
            /// <param name="Hojo">ATSCommon.RodInformation[3]</param>
            public void GetRodInformation(int SidIndex, RodInformation[] Uwa, RodInformation[] Shita, RodInformation[] Hara, RodInformation[] Hojo)
            {
                RodNameList RNL = new RodNameList();
                List<RodInformation>[] data = new List<RodInformation>[5]; //径違いをコレクションに格納
                for (int i = 0; i <= 4; i++) data[i] = new List<RodInformation>();

                //径と強度の組み合わせで本数リストを作成する
                for (int rod = 0; rod < Side[SidIndex].RodMax; rod++)
                {
                    bool find;
                    RodCategorys cat = Side[SidIndex].Rod[rod].cat;
                    int Dm = Side[SidIndex].Rod[rod].Dm;
                    int Strong = Side[SidIndex].Rod[rod].st;

                    find = false;
                    for (int i = 0; i < data[(int)cat].Count; i++)
                    {
                        if (data[(int)cat][i].Dm == Dm && data[(int)cat][i].Strong == Strong)
                        {
                            data[(int)cat][i].num++; find = true; break;
                        }
                    }
                    if (find == false)
                    {
                        data[(int)cat].Add(new RodInformation(Dm, Strong, 1));
                    }

                }

                //本数の多いもので並べ替える
                for (int cat = 1; cat <= 4; cat++)
                {
                    data[cat].Sort(delegate (RodInformation a, RodInformation b)
                    {
                        if (a.num != b.num)
                        {
                            return b.num - a.num;
                        }
                        else if (a.Dm != b.Dm)
                        {
                            return b.Dm - a.Dm;
                        }
                        else
                        {
                            return a.Strong - b.Strong;
                        }

                    });
                    /*
					for (int i = 0; i < data[cat].Count-1; i++)
					{
						for (int j = i + 1; j < data[cat].Count; j++)
						{
							RodInformation work;
							if (data[cat][i].num < data[cat][j].num)
							{
								work = data[cat][i];
								data[cat][i] = data[cat][j];
								data[cat][j] = work;
							}
						}

					}*/

                }

                for (int cat = 1; cat <= 4; cat++)
                {
                    for (int i = 0; i < data[cat].Count; i++)
                    {
                        if (i > 3) break; //3個以上の配列は受け側に用意されていない
                        switch (cat)
                        {
                            case 1:
                                Uwa[i] = data[cat][i];
                                break;
                            case 2:
                                Shita[i] = data[cat][i];
                                break;
                            case 3:
                                Hara[i] = data[cat][i];
                                break;
                            case 4:
                                Hojo[i] = data[cat][i];
                                break;
                        }
                    }
                }

            }

            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// スターラップの本数などの情報を得る
            /// </summary>
            /// <param name="SideINdex">サイドインデックス</param>
            /// <param name="Dm">径</param>
            /// <param name="Strong">強度</param>
            /// <param name="Pitch">ピッチ</param>
            /// <returns>スターラップと中子の本数</returns>
            public int GetStirrupNum(int SideINdex, out int Dm, out int Strong, out int Pitch)
            {
                int num = 0;
                if (stirrup == c.ROD_F) num = 1; else num = 2;
                for (int i = 0; i < Side[SideINdex].NakagoMax; i++)
                {
                    switch (Side[SideINdex].Nakago[i].type)
                    {
                        case c.ROD_Z:
                        case c.ROD_H:
                        case c.ROD_U90:
                        case c.ROD_U110:
                        case c.ROD_U135:
                        case c.ROD_U180:
                        case c.ROD_YOUSETSU:
                            num += 2;
                            break;
                        default:
                            num++;
                            break;
                    }
                }
                Dm = Side[SideINdex].StrDm;
                Strong = Side[SideINdex].StrStrong;
                Pitch = Side[SideINdex].StrPitch;

                return num;
            }

            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 幅止めの本数などの情報を得る
            /// </summary>
            /// <param name="SideIndex">サイドインデックス</param>
            /// <param name="Dm">径</param>
            /// <param name="Strong">強度</param>
            /// <param name="Pitch">ピッチ</param>
            /// <returns>幅止めの本数</returns>
            public int GetHabadomeNum(int SideIndex, out int Dm, out int Strong, out int Pitch)
            {
                int num = 0;
                Dm = 0; Strong = 0; Pitch = 0;
                for (int i = 0; i < Side[SideIndex].HabadomeMax; i++)
                {
                    switch (Side[SideIndex].Habadome[i].type)
                    {
                        case c.ROD_Z:
                        case c.ROD_H:
                        case c.ROD_U90:
                        case c.ROD_U110:
                        case c.ROD_U135:
                        case c.ROD_U180:
                        case c.ROD_YOUSETSU:
                            num += 2;
                            break;
                        default:
                            num++;
                            break;
                    }
                    if (i == 0)
                    {
                        Dm = Side[SideIndex].Habadome[i].Dm;
                        Strong = Side[SideIndex].Habadome[i].strong;
                        Pitch = Side[SideIndex].Habadome[i].Pitch;
                    }
                }
                return num;
            }

            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 一番の太径を返す
            /// </summary>
            /// <param name="SideIndex">サイドインデックス</param>
            /// <returns>径,強度,カテゴリーの配列</returns>
            public int[] GetBigDm(int SideIndex)
            {
                int BigDm = 0, Dm;
                int St = 0;
                int cat = 0;
                int[] rtn = new int[3];
                for (int r = 0; r < Side[SideIndex].RodMax; r++)
                {
                    Dm = Side[SideIndex].Rod[r].Dm;
                    if (Dm > BigDm)
                    {
                        BigDm = Dm;
                        cat = (int)Side[SideIndex].Rod[r].cat;
                        St = Side[SideIndex].Rod[r].st;
                    }
                }
                rtn[0] = BigDm;
                rtn[1] = St;
                rtn[2] = cat;
                return rtn;
            }

            public int[] GetBigDm_forFukashi()
            {
                int BigDm = 0, Dm;
                int St = 0;
                //int cat = 0;
                int[] rtn = new int[2];

                for (int SideIndex = 0; SideIndex < 3; SideIndex++)
                {
                    for (int r = 0; r < Side[SideIndex].RodMax; r++)
                    {
                        if (Side[SideIndex].Rod[r].cat == RodCategorys.Uwa)
                        {
                            Dm = Side[SideIndex].Rod[r].Dm;
                            if (Dm > BigDm)
                            {
                                BigDm = Dm;
                                St = Side[SideIndex].Rod[r].st;
                            }
                        }
                    }
                }
                rtn[0] = BigDm;
                rtn[1] = St;
                return rtn;
            }



            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// グリッドの位置でインデックスを並び替える
            /// →カテゴリー０のものは序列の最後尾に押しやる(削除に使用）
            /// </summary>
            /// <param name="SideIndex">サイドインデックス</param>
            public void SortSideRod(int SideIndex)
            {
                for (int i = 0; i < Side[SideIndex].RodMax - 1; i++)
                {
                    for (int j = i + 1; j < Side[SideIndex].RodMax; j++)
                    {
                        int x1 = Side[SideIndex].Rod[i].Grid[c.X];
                        int y1 = Side[SideIndex].Rod[i].Grid[c.Y];
                        int x2 = Side[SideIndex].Rod[j].Grid[c.X];
                        int y2 = Side[SideIndex].Rod[j].Grid[c.Y];
                        if (Side[SideIndex].Rod[i].cat == 0)
                        {
                            SortSideRod_swap(SideIndex, i, j);
                            continue;
                        }

                        if (y1 > y2)
                        {
                            SortSideRod_swap(SideIndex, i, j);
                            continue;
                        }
                        if (y1 == y2 && x1 > x2) SortSideRod_swap(SideIndex, i, j);

                    }
                }
                RemoveZeroCat(SideIndex);
            }
            private void SortSideRod_swap(int SidIndex, int n1, int n2)
            {
                RodCategorys cat = Side[SidIndex].Rod[n1].cat;
                short Dm = Side[SidIndex].Rod[n1].Dm;
                short st = Side[SidIndex].Rod[n1].st;
                short gx = Side[SidIndex].Rod[n1].Grid[c.X];
                short gy = Side[SidIndex].Rod[n1].Grid[c.Y];

                Side[SidIndex].Rod[n1].cat = Side[SidIndex].Rod[n2].cat;
                Side[SidIndex].Rod[n1].Dm = Side[SidIndex].Rod[n2].Dm;
                Side[SidIndex].Rod[n1].st = Side[SidIndex].Rod[n2].st;
                Side[SidIndex].Rod[n1].Grid[c.X] = Side[SidIndex].Rod[n2].Grid[c.X];
                Side[SidIndex].Rod[n1].Grid[c.Y] = Side[SidIndex].Rod[n2].Grid[c.Y];

                Side[SidIndex].Rod[n2].cat = cat;
                Side[SidIndex].Rod[n2].Dm = Dm;
                Side[SidIndex].Rod[n2].st = st;
                Side[SidIndex].Rod[n2].Grid[c.X] = gx;
                Side[SidIndex].Rod[n2].Grid[c.Y] = gy;

                //ずれた中子を修正する
                for (int n = 0; n < Side[SidIndex].NakagoMax; n++)
                {
                    for (int r = 0; r < Side[SidIndex].Nakago[n].rodlistmax; r++)
                    {
                        if (Side[SidIndex].Nakago[n].rodlist[r] == (short)n1)
                        {
                            Side[SidIndex].Nakago[n].rodlist[r] = (short)n2;
                            continue;
                        }
                        if (Side[SidIndex].Nakago[n].rodlist[r] == (short)n2)
                        {
                            Side[SidIndex].Nakago[n].rodlist[r] = (short)n1;
                        }
                    }
                }

                //ずれた幅止めを修正する
                for (int h = 0; h < Side[SidIndex].HabadomeMax; h++)
                {
                    for (int r = 0; r < Side[SidIndex].Habadome[h].rodlistmax; r++)
                    {
                        if (Side[SidIndex].Habadome[h].rodlist[r] == (short)n1)
                        {
                            Side[SidIndex].Habadome[h].rodlist[r] = (short)n2;
                            continue;
                        }
                        if (Side[SidIndex].Habadome[h].rodlist[r] == (short)n2)
                        {
                            Side[SidIndex].Habadome[h].rodlist[r] = (short)n1;
                        }
                    }
                }
                //ずれた吊上げ筋を修正する
                for (int n = 0; n < Side[SidIndex].TsuriageVerticalMax; n++)
                {
                    for (int r = 0; r < Side[SidIndex].TsuriageVertical[n].rodlistmax; r++)
                    {
                        if (Side[SidIndex].TsuriageVertical[n].rodlist[r] == (short)n1)
                        {
                            Side[SidIndex].TsuriageVertical[n].rodlist[r] = (short)n2;
                            continue;
                        }
                        if (Side[SidIndex].TsuriageVertical[n].rodlist[r] == (short)n2)
                        {
                            Side[SidIndex].TsuriageVertical[n].rodlist[r] = (short)n1;
                        }
                    }
                }


            }

            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 最後尾でカテゴリーが０の鉄筋を削除する
            /// </summary>
            /// <param name="SideIndex">サイドインデックス</param>
            private void RemoveZeroCat(int SideIndex)
            {
                for (int i = Side[SideIndex].RodMax - 1; i >= 0; i--)
                {
                    if (Side[SideIndex].Rod[i].cat == 0) Side[SideIndex].RodMax--;
                    else break;
                }
            }


            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 中子を削除する
            /// </summary>
            /// <param name="SideIndex"></param>
            /// <param name="index"></param>
            public int RemoveNakago(int SideIndex, int index)
            {
                if (index < 0) return -1;
                if (index >= Side[SideIndex].NakagoMax) return -1;

                for (int i = index; i < Side[SideIndex].NakagoMax - 1; i++)
                {
                    Side[SideIndex].Nakago[i].Dm = Side[SideIndex].Nakago[i + 1].Dm;
                    Side[SideIndex].Nakago[i].strong = Side[SideIndex].Nakago[i + 1].strong;
                    Side[SideIndex].Nakago[i].Pitch = Side[SideIndex].Nakago[i + 1].Pitch;
                    Side[SideIndex].Nakago[i].type = Side[SideIndex].Nakago[i + 1].type;
                    Side[SideIndex].Nakago[i].rodlistmax = Side[SideIndex].Nakago[i + 1].rodlistmax;
                    for (int r = 0; r < Side[SideIndex].Nakago[i + 1].rodlistmax; r++)
                    {
                        Side[SideIndex].Nakago[i].rodlist[r] = Side[SideIndex].Nakago[i + 1].rodlist[r];
                    }
                }
                Side[SideIndex].NakagoMax--;
                if (index >= Side[SideIndex].NakagoMax) index--;
                if (index < 0) return -1;
                return index;
            }

            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 幅止めを削除する
            /// </summary>
            /// <param name="SideIndex"></param>
            /// <param name="index"></param>
            public int RemoveHabadome(int SideIndex, int index)
            {
                if (index < 0) return -1;
                if (index >= Side[SideIndex].HabadomeMax) return -1;

                for (int i = index; i < Side[SideIndex].HabadomeMax - 1; i++)
                {
                    Side[SideIndex].Habadome[i].Dm = Side[SideIndex].Habadome[i + 1].Dm;
                    Side[SideIndex].Habadome[i].strong = Side[SideIndex].Habadome[i + 1].strong;
                    Side[SideIndex].Habadome[i].Pitch = Side[SideIndex].Habadome[i + 1].Pitch;
                    Side[SideIndex].Habadome[i].type = Side[SideIndex].Habadome[i + 1].type;
                    Side[SideIndex].Habadome[i].rodlistmax = Side[SideIndex].Habadome[i + 1].rodlistmax;
                    for (int r = 0; r < Side[SideIndex].Habadome[i + 1].rodlistmax; r++)
                    {
                        Side[SideIndex].Habadome[i].rodlist[r] = Side[SideIndex].Habadome[i + 1].rodlist[r];
                    }
                }
                Side[SideIndex].HabadomeMax--;
                if (index >= Side[SideIndex].HabadomeMax) index--;
                if (index < 0) return -1;
                return index;
            }

            /// <summary>
            /// 吊上げ筋（縦）を削除する
            /// </summary>
            /// <param name="SideIndex"></param>
            /// <param name="index"></param>
            /// <returns></returns>
            public int RemoveTsuriageVertical(int SideIndex, int index)
            {
                if (index < 0) return -1;
                if (index >= Side[SideIndex].TsuriageVerticalMax) return -1;

                for (int i = index; i < Side[SideIndex].TsuriageVerticalMax - 1; i++)
                {
                    Side[SideIndex].TsuriageVertical[i].Dm = Side[SideIndex].TsuriageVertical[i + 1].Dm;
                    Side[SideIndex].TsuriageVertical[i].strong = Side[SideIndex].TsuriageVertical[i + 1].strong;
                    Side[SideIndex].TsuriageVertical[i].Pitch = Side[SideIndex].TsuriageVertical[i + 1].Pitch;
                    Side[SideIndex].TsuriageVertical[i].type = Side[SideIndex].TsuriageVertical[i + 1].type;
                    Side[SideIndex].TsuriageVertical[i].rodlistmax = Side[SideIndex].TsuriageVertical[i + 1].rodlistmax;
                    for (int r = 0; r < Side[SideIndex].TsuriageVertical[i + 1].rodlistmax; r++)
                    {
                        Side[SideIndex].TsuriageVertical[i].rodlist[r] = Side[SideIndex].TsuriageVertical[i + 1].rodlist[r];
                    }
                }
                Side[SideIndex].TsuriageVerticalMax--;
                if (index >= Side[SideIndex].TsuriageVerticalMax) index--;
                if (index < 0) return -1;
                return index;
            }


            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// グリッドラインを追加する
            /// </summary>
            /// <param name="SideIndex">サイドインデックス</param>
            /// <param name="dir">方向</param>
            /// <param name="index">グリッドのインデックス</param>
            public void AddGridLine(int SideIndex, int dir, int index)
            {
                for (int r = 0; r < Side[SideIndex].RodMax; r++)
                {
                    if (Side[SideIndex].Rod[r].Grid[dir] > index) Side[SideIndex].Rod[r].Grid[dir]++;
                }
                for (int i = Side[SideIndex].GridMax[dir] - 1; i >= index; i--)
                {
                    if (dir == c.X)
                    {
                        if (i == index)
                        {
                            Side[SideIndex].GridWid[i + 1] = Side[SideIndex].GridWid[i] / 2;
                            Side[SideIndex].GridWid[i] = Side[SideIndex].GridWid[i] / 2;
                        }
                        else
                        {
                            Side[SideIndex].GridWid[i + 1] = Side[SideIndex].GridWid[i];
                        }
                    }
                    if (dir == c.Y)
                    {
                        if (i == index)
                        {
                            Side[SideIndex].GridHi[i + 1] = Side[SideIndex].GridHi[i] / 2;
                            Side[SideIndex].GridHi[i] = Side[SideIndex].GridHi[i] / 2;
                        }
                        else
                        {
                            Side[SideIndex].GridHi[i + 1] = Side[SideIndex].GridHi[i];
                        }
                    }
                }
                Side[SideIndex].GridMax[dir]++;
            }

            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// グリッドラインを削除する
            /// </summary>
            /// <param name="SideIndex">サイドインデックス</param>
            /// <param name="dir">方向</param>
            /// <param name="index">グリッドのインデックス</param>
            public bool DelGridLine(int SideIndex, int dir, int index)
            {
                if (index < 0) return false;
                if (index >= Side[SideIndex].GridMax[dir]) return false;

                //関連する中子と幅止めを削除する
                #region 中子、幅止め、吊上げ筋(縦)の削除
                bool flg;
                do
                {
                    flg = false;
                    for (int n = 0; n < Side[SideIndex].NakagoMax; n++)
                    {
                        for (int r = 0; r < Side[SideIndex].Nakago[n].rodlistmax; r++)
                        {
                            int rod = Side[SideIndex].Nakago[n].rodlist[r];
                            if (Side[SideIndex].Rod[rod].Grid[dir] == index)
                            {
                                flg = true; break;
                            }
                        }
                        if (flg)
                        {
                            RemoveNakago(SideIndex, n);
                            break;
                        }
                    }
                } while (flg);
                do
                {
                    flg = false;
                    for (int n = 0; n < Side[SideIndex].HabadomeMax; n++)
                    {
                        for (int r = 0; r < Side[SideIndex].Habadome[n].rodlistmax; r++)
                        {
                            int rod = Side[SideIndex].Habadome[n].rodlist[r];
                            if (Side[SideIndex].Rod[rod].Grid[dir] == index)
                            {
                                flg = true; break;
                            }
                        }
                        if (flg)
                        {
                            RemoveHabadome(SideIndex, n);
                            break;
                        }
                    }
                } while (flg);
                do
                {
                    flg = false;
                    for (int n = 0; n < Side[SideIndex].TsuriageVerticalMax; n++)
                    {
                        for (int r = 0; r < Side[SideIndex].TsuriageVertical[n].rodlistmax; r++)
                        {
                            int rod = Side[SideIndex].TsuriageVertical[n].rodlist[r];
                            if (Side[SideIndex].Rod[rod].Grid[dir] == index)
                            {
                                flg = true; break;
                            }
                        }
                        if (flg)
                        {
                            RemoveTsuriageVertical(SideIndex, n);
                            break;
                        }
                    }
                } while (flg);
                #endregion

                //関連する鉄筋を削除する
                for (int r = 0; r < Side[SideIndex].RodMax; r++)
                {
                    if (Side[SideIndex].Rod[r].Grid[dir] == index) Side[SideIndex].Rod[r].cat = 0;
                }
                SortSideRod(SideIndex); //並べ替えと削除

                //グリッドの削除
                for (int r = 0; r < Side[SideIndex].RodMax; r++)
                {
                    if (index < Side[SideIndex].Rod[r].Grid[dir]) Side[SideIndex].Rod[r].Grid[dir]--;
                }
                for (int g = index; g < Side[SideIndex].GridMax[dir] - 1; g++)
                {
                    if (dir == c.X) Side[SideIndex].GridWid[g] = Side[SideIndex].GridWid[g + 1];
                    if (dir == c.Y) Side[SideIndex].GridHi[g] = Side[SideIndex].GridHi[g + 1];
                }
                Side[SideIndex].GridMax[dir]--;

                return true;
            }

            /////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// グリッドの横ラインの鉄筋を数える
            /// </summary>
            /// <param name="line"></param>
            /// <returns></returns>
            public int GetLineCount(int SideIndex, int line)
            {
                int count = 0;
                for (int r = 0; r < Side[SideIndex].RodMax; r++)
                {
                    if (Side[SideIndex].Rod[r].Grid[c.Y] == line) count++;
                }
                return count;
            }


            /////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// グリッドから鉄筋のインデックスを得る
            /// </summary>
            /// <param name="SideIndex">サイドインデックス</param>
            /// <param name="gx">グリッド</param>
            /// <param name="gy">グリッド</param>
            /// <returns></returns>
            public int GetRodIndex_FromGrid(int SideIndex, int gx, int gy)
            {
                for (int rod = 0; rod < Side[SideIndex].RodMax; rod++)
                {
                    if (Side[SideIndex].Rod[rod].Grid[c.X] == gx && Side[SideIndex].Rod[rod].Grid[c.Y] == gy) return rod;
                }
                return -1;
            }

            /////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// その端部が有効か否か
            /// </summary>
            /// <param name="SideIndex"></param>
            /// <returns></returns>
            public bool IsEnableSid(int SideIndex)
            {
                if (sideorder[SideIndex] == 0) return false;
                if (Side[SideIndex].BodyWid[c.X] == 0) return false;
                if (Side[SideIndex].BodyWid[c.Y] == 0) return false;

                return true;
            }

            /////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// リストタイプがキャンティーならtrue
            /// </summary>
            /// <returns></returns>
            public bool IsGirTypeCanty()
            {
                if (GirType == GirTypes.CG || GirType == GirTypes.FCG || GirType == GirTypes.CB || GirType == GirTypes.FCB) return true;
                return false;
            }


            /////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// リストタイプが基礎ならtrue
            /// </summary>
            /// <returns></returns>
            public bool IsGirTypeBase()
            {
                if (GirType == GirTypes.FG || GirType == GirTypes.FB || GirType == GirTypes.FCG || GirType == GirTypes.FCB) return true;
                return false;
            }

            /////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// リストタイプが大梁ならtrue
            /// </summary>
            /// <returns></returns>
            public bool IsGirTypeOhobari()
            {
                //0:大梁 1:小梁 2:キャンティ大梁 3:基礎大梁 4:基礎小梁 5:基礎キャンティ 6:キャンティ小梁 7:基礎キャンティ小梁

                if (GirType == GirTypes.G || GirType == GirTypes.CG || GirType == GirTypes.FG || GirType == GirTypes.FCG) return true;
                return false;
            }


            /////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 躯体巾を返す
            /// </summary>
            /// <returns>躯体巾</returns>
            public int GetBodyWid()
            {
                if (IsGirTypeCanty())
                {
                    for (int i = 0; i < 3; i++)
                    {
                        if (sideorder[i] == c.GL_SIDE_ROOT) return Side[i].BodyWid[c.X];
                    }
                }
                else
                {
                    for (int i = 0; i < 3; i++)
                    {
                        if (sideorder[i] == c.GL_SIDE_CENTER) return Side[i].BodyWid[c.X];
                    }
                }
                return -1;
            }

            public int GetBodyHi()
            {
                if (IsGirTypeCanty())
                {
                    for (int i = 0; i < 3; i++)
                    {
                        if (sideorder[i] == c.GL_SIDE_ROOT) return Side[i].BodyWid[c.Y];
                    }
                }
                else
                {
                    for (int i = 0; i < 3; i++)
                    {
                        if (sideorder[i] == c.GL_SIDE_CENTER) return Side[i].BodyWid[c.Y];
                    }
                }
                return -1;
            }

            /// <summary>
            /// 中央・元端のSideインデックスを得る
            /// </summary>
            public int GetConterSideIndex()
            {
                if (IsGirTypeCanty())
                {
                    for (int i = 0; i < 3; i++)
                    {
                        if (sideorder[i] == c.GL_SIDE_ROOT) return i;
                    }
                }
                else
                {
                    for (int i = 0; i < 3; i++)
                    {
                        if (sideorder[i] == c.GL_SIDE_CENTER) return i;
                    }
                }
                return -1;
            }

            ////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 最大の梁背を返す
            /// </summary>
            /// <returns></returns>
            public int GetBodyHiMax()
            {
                int hi = 0;
                for (int i = 0; i < 3; i++)
                {
                    if (sideorder[i] != 0) hi = Math.Max(hi, Side[i].BodyWid[c.Y]);
                }

                return hi;
            }

            public int GetBodyWidMax()
            {
                int wid = 0;
                for (int i = 0; i < 3; i++)
                {
                    if (sideorder[i] != 0) wid = Math.Max(wid, Side[i].BodyWid[c.X]);
                }

                return wid;
            }

            ////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 指定のタイプのリスト端部を返す
            /// </summary>
            /// <param name="type"></param>
            /// <returns></returns>
            public int GetSideorderIndex(int type)
            {
                for (int i = 0; i < 3; i++)
                {
                    if (sideorder[i] == type) return i;
                }
                return -1;
            }


            ////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 四隅の鉄筋の最大径を求める（ダボを判断するために使用）
            /// </summary>
            /// <param name="sid"></param>
            /// <returns></returns>
            public int GetYosumiDm(int sid)
            {
                int rod;
                int[] wid = new int[2];
                int x, y;
                int Dm = 0;

                wid[c.X] = Side[sid].GridMax[c.X]; wid[c.Y] = Side[sid].GridMax[c.Y];

                for (rod = 0; rod < Side[sid].RodMax; rod++)
                {
                    if (Side[sid].Rod[rod].cat != RodCategorys.Uwa && Side[sid].Rod[rod].cat != RodCategorys.Shita) continue;
                    x = Side[sid].Rod[rod].Grid[c.X];
                    y = Side[sid].Rod[rod].Grid[c.Y];
                    if ((x == 0 || x == wid[c.X] - 1) && (y == 0 || y == wid[c.Y] - 1))
                    {
                        if (Dm < Side[sid].Rod[rod].Dm) Dm = Side[sid].Rod[rod].Dm;
                    }
                }

                return Dm;
            }


            ////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 宙吊り筋のなかで一番太い鉄筋を探す
            /// </summary>
            /// <param name="sid"></param>
            /// <returns></returns>
            public int GetTyuzuriDm(int sid)
            {
                int rod;
                int[] wid = new int[2];
                int x, y;
                int Dm = 0;

                wid[c.X] = Side[sid].GridMax[c.X]; wid[c.Y] = Side[sid].GridMax[c.Y];

                for (rod = 0; rod < Side[sid].RodMax; rod++)
                {
                    if (Side[sid].Rod[rod].cat != RodCategorys.Uwa && Side[sid].Rod[rod].cat != RodCategorys.Shita && Side[sid].Rod[rod].cat != RodCategorys.Hojo) continue;
                    x = Side[sid].Rod[rod].Grid[c.X];
                    y = Side[sid].Rod[rod].Grid[c.Y];
                    if ((x == 0 || x == wid[c.X] - 1) && (y != 0 && y != wid[c.Y] - 1))
                    {
                        if (Dm < Side[sid].Rod[rod].Dm) Dm = Side[sid].Rod[rod].Dm;
                    }
                }

                if (Dm == 0) Dm = GetYosumiDm(sid); //宙吊り筋が見つからない場合は、四隅の主筋径を適用する


                return Dm;
            }

            ////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 幅止め筋で一番太い鉄筋を探す
            /// </summary>
            /// <param name="sid"></param>
            /// <param name="Dm"></param>
            /// <param name="Strong"></param>
            /// <returns></returns>
            public bool GetHabadomeDm(int sid, out int Dm, out int Strong)
            {
                int D, S;
                bool flg;

                flg = false;

                D = 0; S = 0;
                for (int i = 0; i < Side[sid].HabadomeMax; i++)
                {
                    if (i == 0)
                    {
                        D = Side[sid].Habadome[i].Dm;
                        S = Side[sid].Habadome[i].strong;
                        flg = true;
                    }
                    else
                    {
                        if (D < Side[sid].Habadome[i].Dm)
                        {
                            D = Side[sid].Habadome[i].Dm;
                            S = Side[sid].Habadome[i].strong;
                        }
                        if (D == Side[sid].Habadome[i].Dm && S < Side[sid].Habadome[i].strong)
                        {
                            D = Side[sid].Habadome[i].Dm;
                            S = Side[sid].Habadome[i].strong;
                        }
                    }
                }
                Dm = D;
                Strong = S;

                return flg;
            }

            ////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// 腹筋で一番太い鉄筋を返す
            /// </summary>
            /// <param name="sid"></param>
            /// <returns></returns>
            public int GetHaraDm(int sid)
            {
                int rod;
                int Dm;

                Dm = 0;
                for (rod = 0; rod < Side[sid].RodMax; rod++)
                {
                    if (Side[sid].Rod[rod].cat != RodCategorys.Hara) continue;
                    if (Dm < Side[sid].Rod[rod].Dm) Dm = Side[sid].Rod[rod].Dm;
                }

                return Dm;
            }

            //////////////////////////////////////////////////////////////////////////////////////////////////////////////
            // 吊上げ筋(横)の本数を得る
            //////////////////////////////////////////////////////////////////////////////////////////////////////////////
            public int GetTsuriageNum(int sid)
            {
                int num;
                RodCategorys cat; bool flg;
                int x, y;
                int[,] t_list = new int[c.GIR_LIST_GRID_HI, 2];
                int t_max;

                t_max = 0;
                for (int i = 0; i < Side[sid].RodMax; i++)
                {
                    cat = Side[sid].Rod[i].cat;
                    if (cat != RodCategorys.Uwa && cat != RodCategorys.Shita) continue; //主筋以外はコンティニュ
                    x = Side[sid].Rod[i].Grid[c.X];
                    y = Side[sid].Rod[i].Grid[c.Y];
                    if (y == 0 || y == Side[sid].GridMax[c.Y] - 1) continue; //1段筋はコンティニュ
                    flg = false;
                    for (int t = 0; t < t_max; t++)
                    {
                        if (t_list[t, 0] == y) { t_list[t, 1]++; flg = true; }
                    }
                    if (!flg)
                    {
                        t_list[t_max, 0] = y;
                        t_list[t_max, 1] = 1;
                        t_max++;
                    }
                }
                num = 0;
                for (int t = 0; t < t_max; t++)
                {
                    if (t_list[t, 1] >= 3) num++;
                }

                return num;
            }

            /// <summary>
            /// 鉄筋の本数リストを返す
            /// </summary>
            /// <param name="SidIndex"></param>
            /// <param name="list"></param>
            public void GetRodCountListForPic(int SidIndex, int[,] list, int index)
            {
                for (int i = 0; i < 9; i++) list[index, i] = 0;

                for (int rod = 0; rod < Side[SidIndex].RodMax; rod++)
                {
                    switch (Side[SidIndex].Rod[rod].cat)
                    {
                        case RodCategorys.Uwa: //上筋
                            if (Side[SidIndex].Rod[rod].Grid[c.Y] == 0)
                            {
                                list[index, 0]++;
                            }
                            else
                            {
                                list[index, 1]++;
                            }
                            break;
                        case RodCategorys.Shita:
                            if (Side[SidIndex].Rod[rod].Grid[c.Y] == Side[SidIndex].GridMax[c.Y] - 1)
                            {
                                list[index, 4]++;
                            }
                            else
                            {
                                list[index, 3]++;
                            }
                            break;
                        case RodCategorys.Hara:
                            list[index, 2]++;
                            list[index, 5] = Side[SidIndex].Rod[rod].Dm;
                            list[index, 6] = Side[SidIndex].Rod[rod].st;
                            break;
                    }
                }
                for (int n = 0; n < Side[SidIndex].NakagoMax; n++)
                {
                    switch (Side[SidIndex].Nakago[n].type)
                    {
                        case c.ROD_U90:
                        case c.ROD_U110:
                        case c.ROD_U135:
                        case c.ROD_U180:
                        case c.ROD_YOUSETSU:
                            list[index, 7] += 2;
                            break;
                        default:
                            list[index, 7]++;
                            break;
                    }
                }
                list[index, 8] = Side[SidIndex].StrPitch;
            }


            ///////////////////////////////////////////////////////////////////////////////////////////////////////////////
            /// <summary>
            /// タイムスタンプを設定する
            /// </summary>
            public void SetEditTime()
            {
                DateTime time = DateTime.Now;
                LastEditTime = time.ToFileTime().ToString();
            }


            /// <summary>
            /// 吊り上げ筋(縦)を全て埋める
            /// </summary>
            /// <param name="side"></param>
            /// <param name="Strong"></param>
            /// <param name="Dm"></param>
            /// <param name="Pitch"></param>
            /// <param name="keijou"></param>
            public void TsuriageVerticalSetFull(int side, int Strong, int Dm, int Pitch, int keijou)
            {
                Side[side].TsuriageVerticalMax = 0;
                for (int rod1 = 0; rod1 < Side[side].RodMax; rod1++)
                {
                    if (Side[side].Rod[rod1].cat == RodCategorys.Uwa && Side[side].Rod[rod1].Grid[c.Y] == 0)
                    {
                        int x1 = Side[side].Rod[rod1].Grid[c.X];
                        for (int rod2 = 0; rod2 < Side[side].RodMax; rod2++)
                        {
                            if (Side[side].Rod[rod2].cat == RodCategorys.Uwa || Side[side].Rod[rod2].cat == RodCategorys.Shita)
                            {
                                int x2 = Side[side].Rod[rod2].Grid[c.X];
                                int y2 = Side[side].Rod[rod2].Grid[c.Y];

                                if (x1 == x2 && y2 >= 1 && y2 < Side[side].GridMax[c.Y] - 1)
                                {
                                    int index = Side[side].TsuriageVerticalMax++;
                                    Side[side].TsuriageVertical[index].strong = (short)Strong;
                                    Side[side].TsuriageVertical[index].Dm = (short)Dm;
                                    Side[side].TsuriageVertical[index].Pitch = (short)Pitch;
                                    Side[side].TsuriageVertical[index].type = (short)keijou;

                                    if (x1 < Side[side].GridMax[c.X] / 2)
                                    {
                                        Side[side].TsuriageVertical[index].rodlist[0] = (short)rod1;
                                        Side[side].TsuriageVertical[index].rodlist[1] = (short)rod2;
                                        Side[side].TsuriageVertical[index].rodlistmax = 2;
                                    }
                                    else
                                    {
                                        Side[side].TsuriageVertical[index].rodlist[0] = (short)rod2;
                                        Side[side].TsuriageVertical[index].rodlist[1] = (short)rod1;
                                        Side[side].TsuriageVertical[index].rodlistmax = 2;
                                    }
                                }
                            }
                        }
                    }
                }
            }


            public void SortSideGrid()
            {
                for (int side = 0; side < 3; side++)
                {
                    List<RodSortBase> rods = new List<RodSortBase>();
                    for (int i = 0; i < Side[side].RodMax; i++)
                    {
                        RodSortBase data = new RodSortBase();
                        data.oldindex = i;
                        data.Grid[c.X] = Side[side].Rod[i].Grid[c.X];
                        data.Grid[c.Y] = Side[side].Rod[i].Grid[c.Y];
                        data.st = Side[side].Rod[i].st;
                        data.Dm = Side[side].Rod[i].Dm;
                        data.cat = Side[side].Rod[i].cat;
                        rods.Add(data);
                    }

                    rods.Sort(delegate (RodSortBase rod1, RodSortBase rod2)
                    {
                        if (rod1.Grid[c.Y] != rod2.Grid[c.Y])
                        {
                            return rod1.Grid[c.Y] - rod2.Grid[c.Y];
                        }
                        else if (rod1.Grid[c.X] != rod2.Grid[c.X])
                        {
                            return rod1.Grid[c.X] - rod2.Grid[c.X];
                        }
                        return 0;
                    });


                    for (int i = 0; i < rods.Count; i++)
                    {
                        SideBase.RodBase.Copy(rods[i], Side[side].Rod[i]);
                    }
                    Side[side].RodMax = (short)rods.Count;

                    #region 中子の整合
                    for (int i = 0; i < Side[side].NakagoMax; i++)
                    {
                        for (int r = 0; r < Side[side].Nakago[i].rodlistmax; r++)
                        {
                            int oldindex = Side[side].Nakago[i].rodlist[r];

                            RodSortBase item = rods.Find(delegate (RodSortBase data)
                            {
                                return data.oldindex == oldindex;
                            });
                            if (item != null)
                            {
                                int newindex = rods.IndexOf(item);
                                Side[side].Nakago[i].rodlist[r] = (short)newindex;
                            }
                        }
                    }
                    #endregion

                    #region 巾止めの整合
                    for (int i = 0; i < Side[side].HabadomeMax; i++)
                    {
                        for (int r = 0; r < Side[side].Habadome[i].rodlistmax; r++)
                        {
                            int oldindex = Side[side].Habadome[i].rodlist[r];

                            RodSortBase item = rods.Find(delegate (RodSortBase data)
                            {
                                return data.oldindex == oldindex;
                            });
                            if (item != null)
                            {
                                int newindex = rods.IndexOf(item);
                                Side[side].Habadome[i].rodlist[r] = (short)newindex;
                            }
                        }
                    }
                    #endregion


                    #region 吊上げ筋(縦)の整合
                    for (int i = 0; i < Side[side].TsuriageVerticalMax; i++)
                    {
                        for (int r = 0; r < Side[side].TsuriageVertical[i].rodlistmax; r++)
                        {
                            int oldindex = Side[side].TsuriageVertical[i].rodlist[r];

                            RodSortBase item = rods.Find(delegate (RodSortBase data)
                            {
                                return data.oldindex == oldindex;
                            });
                            if (item != null)
                            {
                                int newindex = rods.IndexOf(item);
                                Side[side].TsuriageVertical[i].rodlist[r] = (short)newindex;
                            }
                        }
                    }
                    #endregion


                }
            }

            private class RodSortBase : SideBase.RodBase
            {
                public int oldindex;
            }


            #endregion
            //----------------------------------------------------------------------------------------------------

        }

        #endregion
        //☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆
        //★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★



        ////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
        // ↓↓public メソッド ---------------------------------------------------------------------------------------------
        #region public メソッド

        /// <summary>
        /// 定義されたリストの配列の最大数
        /// </summary>
        public int GetLength()
        {
            return Data.Count;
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

        ////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
        /// <summary>
        /// リストデータの読み込み
        /// </summary>
        /// <param name="Filename">ファイルパス</param>
        /// <returns>ファイルオープンに成功したら真</returns>
        public bool ReadList(string Filename)
        {
            return ReadList(Filename, 0);
        }
        /// <param name="mode">mode=1 インポートモード</param>
        public bool ReadList(string Filename, int mode)
        {
            int ls = 0, sid = 0, co = 0, n_co = 0, h_co = 0, n_pos = 0, h_pos = 0, t_co = 0, t_pos = 0, stpos = 0;
            DataRead DR = new DataRead();

            if (mode == 0) Data.Clear();

            int BaseMax = DataMax;
            if (DR.Open(Filename) == false)
            {
                return false;
            }

            int count = 0;
            string name, str; int num; float fnum;

            while (DR.dRead(out name, out str, out num, out fnum))
            {
                if (name == "GirListMax")
                {
                    count = num;
                    if (mode == 0) Data.Clear(); //新規読み込み時のみ
                    for (int i = 0; i < count; i++) AddNewDataArray();
                }
                if (name == "No.")
                {
                    if (mode == 0) ls = num;
                    else ls = BaseMax + num;
                }

                if (name == "Flor") Data[ls].flor = str;
                if (name == "Name") Data[ls].name = str;

                if (name == "LastEditTime") Data[ls].LastEditTime = str;

                if (name == "ListType") Data[ls].GirType = (GirTypes)num;
                if (name == "Stirrup") Data[ls].stirrup = (short)num;
                if (name == "Captay") Data[ls].captay = (short)num;
                if (name == "Tsuriage") Data[ls].Tsuriage = (short)num;
                if (name == "State") Data[ls].state = (short)num;

                if (name == "TeityakuType") Data[ls].TeityakuType = (ListUseTeityakuTypes)num;

                if (name == "StirrupUtitugiKind") Data[ls].GirListUtitugi = (GirListUtitugis)num;

                if (name == "CenterTopCutOff_Enable") Data[ls].CenterTopCutOff.Enable = num != 0;
                if (name == "CenterTopCutOff_Unification") Data[ls].CenterTopCutOff.bUnification = num != 0;
                if (name == "CenterTopCutOff_Type") Data[ls].CenterTopCutOff.CutOffType = (CenterTopCutOffTypes)num;
                if (name == "CenterTopCutOff_ValueUwaPri") Data[ls].CenterTopCutOff.ValueUwaPri = num;
                if (name == "CenterTopCutOff_ValueUwaSec") Data[ls].CenterTopCutOff.ValueUwaSec = num;
                if (name == "CenterTopCutOff_ValueShitaPri") Data[ls].CenterTopCutOff.ValueShitaPri = num;
                if (name == "CenterTopCutOff_ValueShitaSec") Data[ls].CenterTopCutOff.ValueShitaSec = num;

				if (name == "bEtcList") Data[ls].bEtcList = num != 0;
				if (name == "EtcListID") Data[ls].EtcListID = num;

				if (name == "Side") sid = (short)num;
                if (name == "SideOrder") Data[ls].sideorder[sid] = (short)num;
                if (name == "SideOrderList") Data[ls].sideorder_list[sid] = str;
                if (name == "BodyWidth") Data[ls].Side[sid].BodyWid[c.X] = (short)num;
                if (name == "BodyHight") Data[ls].Side[sid].BodyWid[c.Y] = (short)num;
                if (name == "HanchiBase") Data[ls].Side[sid].HanchiBase = (short)num;
                if (name == "HanchiDist") Data[ls].Side[sid].HanchiDist = (short)num;
                if (name == "CutOffBase") Data[ls].Side[sid].CutOffBase = (short)num;

                if (name == "CutOffLenUwaPri") Data[ls].Side[sid].CutOffLen[0, 0] = (short)num;
                if (name == "CutOffLenUwaSec") Data[ls].Side[sid].CutOffLen[0, 1] = (short)num;
                if (name == "CutOffLenShitaPri") Data[ls].Side[sid].CutOffLen[1, 0] = (short)num;
                if (name == "CutOffLenShitaSec") Data[ls].Side[sid].CutOffLen[1, 1] = (short)num;

                if (name == "StrDm") Data[ls].Side[sid].StrDm = (short)num;
                if (name == "StrPitch") Data[ls].Side[sid].StrPitch = (short)num;
                if (name == "StrStrong") Data[ls].Side[sid].StrStrong = (short)num;
                if (name == "GridMaxX") Data[ls].Side[sid].GridMax[c.X] = (short)num;
                if (name == "GridMaxY") Data[ls].Side[sid].GridMax[c.Y] = (short)num;
                if (name == "count") co = (short)num;
                if (name == "GridWidth") Data[ls].Side[sid].GridWid[co] = fnum;
                if (name == "GridHi") Data[ls].Side[sid].GridHi[co] = fnum;
                if (name == "RodMax") Data[ls].Side[sid].RodMax = (short)num;
                if (name == "GridX") Data[ls].Side[sid].Rod[co].Grid[c.X] = (short)num;
                if (name == "GridY") Data[ls].Side[sid].Rod[co].Grid[c.Y] = (short)num;
                if (name == "Dm") Data[ls].Side[sid].Rod[co].Dm = (short)num;
                if (name == "Cat") Data[ls].Side[sid].Rod[co].cat = (RodCategorys)num;
                if (name == "Strong") Data[ls].Side[sid].Rod[co].st = (short)num;
                if (name == "NakagoMax") Data[ls].Side[sid].NakagoMax = (short)num;
                if (name == "n_count") n_co = (short)num;
                if (name == "NakagoType") Data[ls].Side[sid].Nakago[n_co].type = (short)num;
                if (name == "NakagoDm") Data[ls].Side[sid].Nakago[n_co].Dm = (short)num;
                if (name == "NakagoPitch") Data[ls].Side[sid].Nakago[n_co].Pitch = (short)num;
                if (name == "NakagoStrong") Data[ls].Side[sid].Nakago[n_co].strong = (short)num;
                if (name == "NakagoRodlistmax") Data[ls].Side[sid].Nakago[n_co].rodlistmax = (short)num;
                if (name == "n_pos") n_pos = (short)num;
                if (name == "NakagoRodlist") Data[ls].Side[sid].Nakago[n_co].rodlist[n_pos] = (short)num;

                if (name == "HabadomeMax") Data[ls].Side[sid].HabadomeMax = (short)num;
                if (name == "h_count") h_co = (short)num;
                if (name == "HabadomeType") Data[ls].Side[sid].Habadome[h_co].type = (short)num;
                if (name == "HabadomeDm") Data[ls].Side[sid].Habadome[h_co].Dm = (short)num;
                if (name == "HabadomePitch") Data[ls].Side[sid].Habadome[h_co].Pitch = (short)num;
                if (name == "HabadomeStrong") Data[ls].Side[sid].Habadome[h_co].strong = (short)num;
                if (name == "HabadomeRodlistmax") Data[ls].Side[sid].Habadome[h_co].rodlistmax = (short)num;
                if (name == "h_pos") h_pos = (short)num;
                if (name == "HabadomeRodlist") Data[ls].Side[sid].Habadome[h_co].rodlist[h_pos] = (short)num;

                if (name == "TsuriageVerticalMax") Data[ls].Side[sid].TsuriageVerticalMax = (short)num;
                if (name == "t_count") t_co = (short)num;
                if (name == "TsuriageVerticalType") Data[ls].Side[sid].TsuriageVertical[t_co].type = (short)num;
                if (name == "TsuriageVerticalDm") Data[ls].Side[sid].TsuriageVertical[t_co].Dm = (short)num;
                if (name == "TsuriageVerticalPitch") Data[ls].Side[sid].TsuriageVertical[t_co].Pitch = (short)num;
                if (name == "TsuriageVerticalStrong") Data[ls].Side[sid].TsuriageVertical[t_co].strong = (short)num;
                if (name == "TsuriageVerticalRodlistmax") Data[ls].Side[sid].TsuriageVertical[t_co].rodlistmax = (short)num;
                if (name == "t_pos") t_pos = (short)num;
                if (name == "TsuriageVerticalRodlist") Data[ls].Side[sid].TsuriageVertical[t_co].rodlist[t_pos] = (short)num;

                if (name == "HaraTeityakuEnable") Data[ls].Side[sid].Hara.Teityaku.enable = num == 0 ? false : true;
                if (name == "HaraTeityakuL1") Data[ls].Side[sid].Hara.Teityaku.L1 = (short)num;
                if (name == "HaraTeityakuLength") Data[ls].Side[sid].Hara.Teityaku.length = (short)num;
                if (name == "TsuriageMode") Data[ls].Side[sid].Tsuriage.mode = (short)num;
                if (name == "TsuriageStrong") Data[ls].Side[sid].Tsuriage.Strong = (short)num;
                if (name == "TsuriageDm") Data[ls].Side[sid].Tsuriage.Dm = (short)num;
                if (name == "TsuriagePitch") Data[ls].Side[sid].Tsuriage.Pitch = (short)num;
                if (name == "StirrupLoPer4Type") Data[ls].Side[sid].StirrupLoPer4.LoPer4 = (StirrupLoPer4Types)num;
                if (name == "StirrupLoPer4Range") Data[ls].Side[sid].StirrupLoPer4.Range = num;
                if (name == "StirrupUtitugiJointLen") Data[ls].Side[sid].CUtitugi.JointLength = num;
                if (name == "StirrupUtitugiDistance") Data[ls].Side[sid].CUtitugi.Distance = num;
                if (name == "StirrupUtitugiDansu") Data[ls].Side[sid].CUtitugi.Dansu = num;
                if (name == "StirrupUtitugiPosCount") stpos = num;
                if (name == "StirrupUtitugiPositionH") Data[ls].Side[sid].CUtitugi.PositionH[stpos] = num;


            }
            DR.Close();

            //次のリリースで削除する
            foreach (DataArray data in Data)
            {
                data.SortSideGrid();
            }


            return true;
        }

        ////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
        /// <summary>
        /// リストデータの書き出し
        /// </summary>
        /// <param name="Filename">ファイルパス</param>
        /// <returns>ファイルオープンに成功したら真</returns>
        public bool WriteList(string Filename)
        {
            return WriteList(Filename, 0);
        }

        /// <param name="mode">mode=1でエクスポートモード</param>
        public bool WriteList(string Filename, int mode)
        {
            DataWrite DW = new DataWrite();

            if (DW.Open(Filename) == false)
            {
                return false;
            }

            int ls;

            int count; //リストの最大値

            for (ls = 0, count = 0; ls < DataMax; ls++)
            {
                if (mode == 1 && Data[ls].state != 1) continue;
                if (Data[ls].state != -1) count++;
            }


            DW.dString(":: GirList format Version 2.00 ::"); DW.dEnter();
            DW.dWrite("GirListMax", count, 10); DW.dEnter();
            for (ls = 0, count = 0; ls < DataMax; ls++)
            {
                if (mode == 1 && Data[ls].state != 1) continue;
                if (Data[ls].state == -1) continue;
                DW.dString("+++++");
                DW.dWrite("No.", count, 10);
                DW.dWrite("Flor", Data[ls].flor, 10);
                DW.dWrite("Name", Data[ls].name, 10);
                DW.dWrite("ListType", (int)Data[ls].GirType, 5);
                DW.dEnter();
                DW.dWrite("LastEditTime", Data[ls].LastEditTime, 30);
                DW.dEnter();
                DW.dWrite("Stirrup", Data[ls].stirrup, 10);
                DW.dWrite("Captay", Data[ls].captay, 10);
                DW.dWrite("Tsuriage", Data[ls].Tsuriage, 5);
                DW.dWrite("State", 0, 5);
                DW.dEnter();
                DW.dWrite("TeityakuType", (int)Data[ls].TeityakuType, 3);
                DW.dEnter();
                DW.dWrite("StirrupUtitugiKind", (int)Data[ls].GirListUtitugi, 5);
                DW.dEnter();
                DW.dWrite("CenterTopCutOff_Enable", Data[ls].CenterTopCutOff.Enable, 5);
                DW.dWrite("CenterTopCutOff_Unification", Data[ls].CenterTopCutOff.bUnification, 5);
                DW.dWrite("CenterTopCutOff_Type", (int)Data[ls].CenterTopCutOff.CutOffType, 5);
                DW.dEnter();
                DW.dWrite("CenterTopCutOff_ValueUwaPri", Data[ls].CenterTopCutOff.ValueUwaPri, 5);
                DW.dWrite("CenterTopCutOff_ValueUwaSec", Data[ls].CenterTopCutOff.ValueUwaSec, 5);
                DW.dWrite("CenterTopCutOff_ValueShitaPri", Data[ls].CenterTopCutOff.ValueShitaPri, 5);
                DW.dWrite("CenterTopCutOff_ValueShitaSec", Data[ls].CenterTopCutOff.ValueShitaSec, 5);
                DW.dEnter();
				DW.dWrite("bEtcList", Data[ls].bEtcList, 5);
				DW.dWrite("EtcListID", Data[ls].EtcListID, 5);
				DW.dEnter();


				for (int sid = 0; sid < 3; sid++)
                {
                    DW.dString("---");
                    DW.dWrite("Side", sid, 5);
                    DW.dString("---");
                    DW.dEnter();
                    DW.dWrite("SideOrder", Data[ls].sideorder[sid], 5);
                    DW.dWrite("SideOrderList", Data[ls].sideorder_list[sid], 20);
                    DW.dEnter();
                    DW.dWrite("BodyWidth", Data[ls].Side[sid].BodyWid[c.X], 5);
                    DW.dWrite("BodyHight", Data[ls].Side[sid].BodyWid[c.Y], 5);
                    DW.dWrite("HanchiBase", Data[ls].Side[sid].HanchiBase, 5);
                    DW.dWrite("HanchiDist", Data[ls].Side[sid].HanchiDist, 5);
                    DW.dWrite("CutOffBase", Data[ls].Side[sid].CutOffBase, 5);
                    DW.dWrite("CutOffLenUwaPri", Data[ls].Side[sid].CutOffLen[0, 0], 5);
                    DW.dWrite("CutOffLenUwaSec", Data[ls].Side[sid].CutOffLen[0, 1], 5);
                    DW.dWrite("CutOffLenShitaPri", Data[ls].Side[sid].CutOffLen[1, 0], 5);
                    DW.dWrite("CutOffLenShitaSec", Data[ls].Side[sid].CutOffLen[1, 1], 5);
                    DW.dWrite("StrDm", Data[ls].Side[sid].StrDm, 5);
                    DW.dWrite("StrPitch", Data[ls].Side[sid].StrPitch, 5);
                    DW.dWrite("StrStrong", Data[ls].Side[sid].StrStrong, 5);
                    DW.dEnter();
                    DW.dWrite("GridMaxX", Data[ls].Side[sid].GridMax[c.X], 5);
                    DW.dWrite("GridMaxY", Data[ls].Side[sid].GridMax[c.Y], 5);
                    DW.dEnter();
                    for (int i = 0; i < Data[ls].Side[sid].GridMax[c.X] - 1; i++)
                    {
                        DW.dWrite("count", i, 5);
                        DW.dWrite("GridWidth", Data[ls].Side[sid].GridWid[i], 10);
                        DW.dEnter();
                    }
                    for (int i = 0; i < Data[ls].Side[sid].GridMax[c.Y] - 1; i++)
                    {
                        DW.dWrite("count", i, 5);
                        DW.dWrite("GridHi   ", Data[ls].Side[sid].GridHi[i], 10);
                        DW.dEnter();
                    }
                    DW.dWrite("RodMax", Data[ls].Side[sid].RodMax, 10); DW.dEnter();
                    for (int i = 0; i < Data[ls].Side[sid].RodMax; i++)
                    {
                        DW.dWrite("count", i, 5);
                        DW.dWrite("GridX", Data[ls].Side[sid].Rod[i].Grid[c.X], 5);
                        DW.dWrite("GridY", Data[ls].Side[sid].Rod[i].Grid[c.Y], 5);
                        DW.dWrite("Dm", Data[ls].Side[sid].Rod[i].Dm, 5);
                        DW.dWrite("Cat", (int)Data[ls].Side[sid].Rod[i].cat, 5);
                        DW.dWrite("Strong", Data[ls].Side[sid].Rod[i].st, 5);
                        DW.dEnter();
                    }
                    DW.dWrite("NakagoMax", Data[ls].Side[sid].NakagoMax, 5); DW.dEnter();
                    for (int i = 0; i < Data[ls].Side[sid].NakagoMax; i++)
                    {
                        DW.dWrite("n_count", i, 5);
                        DW.dWrite("NakagoType", Data[ls].Side[sid].Nakago[i].type, 5);
                        DW.dWrite("NakagoDm", Data[ls].Side[sid].Nakago[i].Dm, 5);
                        DW.dWrite("NakagoPitch", Data[ls].Side[sid].Nakago[i].Pitch, 5);
                        DW.dWrite("NakagoStrong", Data[ls].Side[sid].Nakago[i].strong, 5);
                        DW.dEnter();
                        DW.dWrite("NakagoRodlistmax", Data[ls].Side[sid].Nakago[i].rodlistmax, 5);
                        DW.dEnter();
                        for (int j = 0; j < Data[ls].Side[sid].Nakago[i].rodlistmax; j++)
                        {
                            DW.dWrite("n_pos", j, 5);
                            DW.dWrite("NakagoRodlist", Data[ls].Side[sid].Nakago[i].rodlist[j], 5);
                            DW.dEnter();
                        }
                    }
                    DW.dWrite("HabadomeMax", Data[ls].Side[sid].HabadomeMax, 5); DW.dEnter();
                    for (int i = 0; i < Data[ls].Side[sid].HabadomeMax; i++)
                    {
                        DW.dWrite("h_count", i, 5);
                        DW.dWrite("HabadomeType", Data[ls].Side[sid].Habadome[i].type, 5);
                        DW.dWrite("HabadomeDm", Data[ls].Side[sid].Habadome[i].Dm, 5);
                        DW.dWrite("HabadomePitch", Data[ls].Side[sid].Habadome[i].Pitch, 5);
                        DW.dWrite("HabadomeStrong", Data[ls].Side[sid].Habadome[i].strong, 5);
                        DW.dEnter();
                        DW.dWrite("HabadomeRodlistmax", Data[ls].Side[sid].Habadome[i].rodlistmax, 5);
                        DW.dEnter();
                        for (int j = 0; j < Data[ls].Side[sid].Habadome[i].rodlistmax; j++)
                        {
                            DW.dWrite("h_pos", j, 5);
                            DW.dWrite("HabadomeRodlist", Data[ls].Side[sid].Habadome[i].rodlist[j], 5);
                            DW.dEnter();
                        }
                    }
                    DW.dWrite("TsuriageVerticalMax", Data[ls].Side[sid].TsuriageVerticalMax, 5); DW.dEnter();
                    for (int i = 0; i < Data[ls].Side[sid].TsuriageVerticalMax; i++)
                    {
                        DW.dWrite("t_count", i, 5);
                        DW.dWrite("TsuriageVerticalType", Data[ls].Side[sid].TsuriageVertical[i].type, 5);
                        DW.dWrite("TsuriageVerticalDm", Data[ls].Side[sid].TsuriageVertical[i].Dm, 5);
                        DW.dWrite("TsuriageVerticalPitch", Data[ls].Side[sid].TsuriageVertical[i].Pitch, 5);
                        DW.dWrite("TsuriageVerticalStrong", Data[ls].Side[sid].TsuriageVertical[i].strong, 5);
                        DW.dEnter();
                        DW.dWrite("TsuriageVerticalRodlistmax", Data[ls].Side[sid].TsuriageVertical[i].rodlistmax, 5);
                        DW.dEnter();
                        for (int j = 0; j < Data[ls].Side[sid].TsuriageVertical[i].rodlistmax; j++)
                        {
                            DW.dWrite("t_pos", j, 5);
                            DW.dWrite("TsuriageVerticalRodlist", Data[ls].Side[sid].TsuriageVertical[i].rodlist[j], 5);
                            DW.dEnter();
                        }
                    }
                    DW.dWrite("HaraTeityakuEnable", Data[ls].Side[sid].Hara.Teityaku.enable == true ? 1 : 0, 3);
                    DW.dWrite("HaraTeityakuL1", Data[ls].Side[sid].Hara.Teityaku.L1, 3);
                    DW.dWrite("HaraTeityakuLength", Data[ls].Side[sid].Hara.Teityaku.length, 3);
                    DW.dEnter();
                    DW.dWrite("TsuriageMode", Data[ls].Side[sid].Tsuriage.mode, 3);
                    DW.dWrite("TsuriageStrong", Data[ls].Side[sid].Tsuriage.Strong, 3);
                    DW.dWrite("TsuriageDm", Data[ls].Side[sid].Tsuriage.Dm, 5);
                    DW.dWrite("TsuriagePitch", Data[ls].Side[sid].Tsuriage.Pitch, 10);
                    DW.dEnter();

                    DW.dWrite("StirrupLoPer4Type", (int)Data[ls].Side[sid].StirrupLoPer4.LoPer4, 3);
                    DW.dWrite("StirrupLoPer4Range", Data[ls].Side[sid].StirrupLoPer4.Range, 5);
                    DW.dEnter();

                    DW.dWrite("StirrupUtitugiJointLen", Data[ls].Side[sid].CUtitugi.JointLength, 5);
                    DW.dWrite("StirrupUtitugiDistance", Data[ls].Side[sid].CUtitugi.Distance, 5);
                    DW.dWrite("StirrupUtitugiDansu", Data[ls].Side[sid].CUtitugi.Dansu, 5);
                    DW.dEnter();
                    for (int i = 0; i < 10; i++)
                    {
                        DW.dWrite("StirrupUtitugiPosCount", i, 5);
                        DW.dWrite("StirrupUtitugiPositionH", Data[ls].Side[sid].CUtitugi.PositionH[i], 5);
                        DW.dEnter();
                    }
                }
                count++;
            }

            DW.Close();

            return true;
        }


        ////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
        /// <summary>
        /// リストをコピーする
        /// </summary>
        /// <param name="source_index">コピー元のインデックス</param>
        /// <param name="distination_index">コピー先のインデックス</param>
        /// <returns></returns>
        public bool CopyList(int source_index, int distination_index)
        {
            return CopyList(source_index, distination_index, false);
        }
        public bool CopyList(int source_index, int destination_index, bool undo)
        {
            if (undo == false)
            {
                if (source_index < 0 || source_index >= DataMax) return false;
            }

            Data[destination_index].state = Data[source_index].state;
            Data[destination_index].flor = Data[source_index].flor;
            Data[destination_index].name = Data[source_index].name;
            Data[destination_index].GirType = Data[source_index].GirType;
            Data[destination_index].stirrup = Data[source_index].stirrup;
            Data[destination_index].captay = Data[source_index].captay;
            Data[destination_index].Tsuriage = Data[source_index].Tsuriage;
            Data[destination_index].GirListUtitugi = Data[source_index].GirListUtitugi;

			Data[destination_index].bEtcList = Data[source_index].bEtcList;
			Data[destination_index].EtcListID = Data[source_index].EtcListID;


			Data[destination_index].LastEditTime = Data[source_index].LastEditTime;
            for (int sid = 0; sid < 3; sid++)
            {
                Data[destination_index].sideorder[sid] = Data[source_index].sideorder[sid];
                Data[destination_index].sideorder_list[sid] = Data[source_index].sideorder_list[sid];
                CopyListSide(source_index, sid, destination_index, sid, undo);
            }

            return true;
        }


        ////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
        /// <summary>
        /// リストのサイドをコピーする
        /// </summary>
        /// <param name="source_index">コピー元インデックス</param>
        /// <param name="source_side">コピー元のサイド</param>
        /// <param name="destination_index">コピー先のインデックス</param>
        /// <param name="destination_side">コピー先のサイド</param>
        /// <returns></returns>
        public bool CopyListSide(int source_index, int source_side, int destination_index, int destination_side)
        {
            return CopyListSide(source_index, source_side, destination_index, destination_side, false);
        }
        public bool CopyListSide(int source_index, int source_side, int destination_index, int destination_side, bool undo)
        {
            return CopyListSide(source_index, source_side, destination_index, destination_side, undo, true);
        }
        public bool CopyListSide(int source_index, int source_side, int destination_index, int destination_side, bool undo, bool side_copy)
        {
            if (undo == false)
            {
                if (source_index < 0 || source_index >= DataMax) return false;
            }
            if (source_side < 0 || source_side > 2) return false;
            if (destination_side < 0 || destination_side > 2) return false;

            if (side_copy)
            {
                Data[destination_index].sideorder[destination_side] = Data[source_index].sideorder[source_side];
                Data[destination_index].sideorder_list[destination_side] = Data[source_index].sideorder_list[source_side];
            }

            Data[destination_index].Side[destination_side].BodyWid[c.X] = Data[source_index].Side[source_side].BodyWid[c.X];
            Data[destination_index].Side[destination_side].BodyWid[c.Y] = Data[source_index].Side[source_side].BodyWid[c.Y];
            Data[destination_index].Side[destination_side].GridMax[c.X] = Data[source_index].Side[source_side].GridMax[c.X];
            Data[destination_index].Side[destination_side].GridMax[c.Y] = Data[source_index].Side[source_side].GridMax[c.Y];
            Data[destination_index].Side[destination_side].HanchiBase = Data[source_index].Side[source_side].HanchiBase;
            Data[destination_index].Side[destination_side].HanchiDist = Data[source_index].Side[source_side].HanchiDist;
            Data[destination_index].Side[destination_side].CutOffBase = Data[source_index].Side[source_side].CutOffBase;
            Data[destination_index].Side[destination_side].CutOffLen[0, 0] = Data[source_index].Side[source_side].CutOffLen[0, 0];
            Data[destination_index].Side[destination_side].CutOffLen[0, 1] = Data[source_index].Side[source_side].CutOffLen[0, 1];
            Data[destination_index].Side[destination_side].CutOffLen[1, 0] = Data[source_index].Side[source_side].CutOffLen[1, 0];
            Data[destination_index].Side[destination_side].CutOffLen[1, 1] = Data[source_index].Side[source_side].CutOffLen[1, 1];
            for (int i = 0; i < c.GIR_LIST_GRID_WID; i++) Data[destination_index].Side[destination_side].GridWid[i] = Data[source_index].Side[source_side].GridWid[i];
            for (int i = 0; i < c.GIR_LIST_GRID_HI; i++) Data[destination_index].Side[destination_side].GridHi[i] = Data[source_index].Side[source_side].GridHi[i];

            Data[destination_index].Side[destination_side].RodMax = Data[source_index].Side[source_side].RodMax;
            for (int r = 0; r < Data[source_index].Side[source_side].RodMax; r++)
            {
                Data[destination_index].Side[destination_side].Rod[r].Grid[0] = Data[source_index].Side[source_side].Rod[r].Grid[0];
                Data[destination_index].Side[destination_side].Rod[r].Grid[1] = Data[source_index].Side[source_side].Rod[r].Grid[1];
                Data[destination_index].Side[destination_side].Rod[r].Dm = Data[source_index].Side[source_side].Rod[r].Dm;
                Data[destination_index].Side[destination_side].Rod[r].cat = Data[source_index].Side[source_side].Rod[r].cat;
                Data[destination_index].Side[destination_side].Rod[r].st = Data[source_index].Side[source_side].Rod[r].st;
            }

            Data[destination_index].Side[destination_side].NakagoMax = Data[source_index].Side[source_side].NakagoMax;
            for (int n = 0; n < Data[source_index].Side[source_side].NakagoMax; n++)
            {
                for (int i = 0; i < 4; i++) Data[destination_index].Side[destination_side].Nakago[n].rodlist[i] = Data[source_index].Side[source_side].Nakago[n].rodlist[i];
                Data[destination_index].Side[destination_side].Nakago[n].rodlistmax = Data[source_index].Side[source_side].Nakago[n].rodlistmax;
                Data[destination_index].Side[destination_side].Nakago[n].type = Data[source_index].Side[source_side].Nakago[n].type;
                Data[destination_index].Side[destination_side].Nakago[n].Dm = Data[source_index].Side[source_side].Nakago[n].Dm;
                Data[destination_index].Side[destination_side].Nakago[n].Pitch = Data[source_index].Side[source_side].Nakago[n].Pitch;
                Data[destination_index].Side[destination_side].Nakago[n].strong = Data[source_index].Side[source_side].Nakago[n].strong;
            }

            Data[destination_index].Side[destination_side].HabadomeMax = Data[source_index].Side[source_side].HabadomeMax;
            for (int n = 0; n < Data[source_index].Side[source_side].HabadomeMax; n++)
            {
                for (int i = 0; i < 4; i++) Data[destination_index].Side[destination_side].Habadome[n].rodlist[i] = Data[source_index].Side[source_side].Habadome[n].rodlist[i];
                Data[destination_index].Side[destination_side].Habadome[n].rodlistmax = Data[source_index].Side[source_side].Habadome[n].rodlistmax;
                Data[destination_index].Side[destination_side].Habadome[n].type = Data[source_index].Side[source_side].Habadome[n].type;
                Data[destination_index].Side[destination_side].Habadome[n].Dm = Data[source_index].Side[source_side].Habadome[n].Dm;
                Data[destination_index].Side[destination_side].Habadome[n].Pitch = Data[source_index].Side[source_side].Habadome[n].Pitch;
                Data[destination_index].Side[destination_side].Habadome[n].strong = Data[source_index].Side[source_side].Habadome[n].strong;
            }

            Data[destination_index].Side[destination_side].TsuriageVerticalMax = Data[source_index].Side[source_side].TsuriageVerticalMax;
            for (int n = 0; n < Data[source_index].Side[source_side].TsuriageVerticalMax; n++)
            {
                for (int i = 0; i < 4; i++) Data[destination_index].Side[destination_side].TsuriageVertical[n].rodlist[i] = Data[source_index].Side[source_side].TsuriageVertical[n].rodlist[i];
                Data[destination_index].Side[destination_side].TsuriageVertical[n].rodlistmax = Data[source_index].Side[source_side].TsuriageVertical[n].rodlistmax;
                Data[destination_index].Side[destination_side].TsuriageVertical[n].type = Data[source_index].Side[source_side].TsuriageVertical[n].type;
                Data[destination_index].Side[destination_side].TsuriageVertical[n].Dm = Data[source_index].Side[source_side].TsuriageVertical[n].Dm;
                Data[destination_index].Side[destination_side].TsuriageVertical[n].Pitch = Data[source_index].Side[source_side].TsuriageVertical[n].Pitch;
                Data[destination_index].Side[destination_side].TsuriageVertical[n].strong = Data[source_index].Side[source_side].TsuriageVertical[n].strong;
            }

            Data[destination_index].Side[destination_side].StrDm = Data[source_index].Side[source_side].StrDm;
            Data[destination_index].Side[destination_side].StrPitch = Data[source_index].Side[source_side].StrPitch;
            Data[destination_index].Side[destination_side].StrStrong = Data[source_index].Side[source_side].StrStrong;

            Data[destination_index].Side[destination_side].Hara.Teityaku.enable = Data[source_index].Side[source_side].Hara.Teityaku.enable;
            Data[destination_index].Side[destination_side].Hara.Teityaku.L1 = Data[source_index].Side[source_side].Hara.Teityaku.L1;
            Data[destination_index].Side[destination_side].Hara.Teityaku.length = Data[source_index].Side[source_side].Hara.Teityaku.length;

            Data[destination_index].Side[destination_side].Tsuriage.mode = Data[source_index].Side[source_side].Tsuriage.mode;
            Data[destination_index].Side[destination_side].Tsuriage.Strong = Data[source_index].Side[source_side].Tsuriage.Strong;
            Data[destination_index].Side[destination_side].Tsuriage.Dm = Data[source_index].Side[source_side].Tsuriage.Dm;
            Data[destination_index].Side[destination_side].Tsuriage.Pitch = Data[source_index].Side[source_side].Tsuriage.Pitch;

            Data[destination_index].Side[destination_side].StirrupLoPer4.LoPer4 = Data[source_index].Side[source_side].StirrupLoPer4.LoPer4;
            Data[destination_index].Side[destination_side].StirrupLoPer4.Range = Data[source_index].Side[source_side].StirrupLoPer4.Range;
            StirrupUtitugiPosition.Copy(Data[source_index].Side[source_side].CUtitugi, Data[destination_index].Side[destination_side].CUtitugi);

            return true;
        }


        ////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
        /// <summary>
        /// リストを削除する
        /// </summary>
        /// <param name="index">インデックス</param>
        public void RemoveList(int index)
        {
            Data.RemoveAt(index);
        }


        ////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
        /// <summary>
        /// リストのインデックスを得る
        /// </summary>
        /// <param name="flor">階</param>
        /// <param name="name">リスト名</param>
        /// <returns></returns>
        public int GetListIndex(string FlorName, string name, Flor CFlor)
        {

            int fl_index;
            fl_index = CFlor.GetFlorIndex(FlorName);
            if (fl_index != -1)
            {
                do
                {
                    string fname = CFlor[fl_index].Name;
                    for (int i = 0; i < DataMax; i++)
                    {
                        if (Data[i].name == name && Data[i].flor == fname) return i;
                    }
                    fl_index--;

                } while (fl_index >= 0);
            }
            return -1;

        }

        /// <summary>
        /// リストのインデックスを得る
        /// </summary>
        /// <param name="flor">階</param>
        /// <param name="name">リスト名</param>
        /// <returns></returns>
        public int GetListIndex2(string FlorName, string name, Flor CFlor)
        {
            int fl_index;
            fl_index = CFlor.GetFlorIndex(FlorName);
            if (fl_index != -1)
            {
                for (int i = 0; i < DataMax; i++)
                {
                    if (Data[i].name == name && Data[i].flor == FlorName) return i;
                }
            }
            return -1;
        }

        public int GetListIndex_plain(string FlorName, string name)
        {
            for (int i = 0; i < DataMax; i++)
            {
                if (Data[i].name == name && Data[i].flor == FlorName) return i;
            }
            return -1;
        }

        public DataArray GetList(string FlorName, string name, Flor CFlor)
        {
            int index = GetListIndex(FlorName, name, CFlor);
            if (index == -1) return null;
            return Data[index];
        }

        /////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
        /// <summary>
        /// リストをコピーする(DataArray版)
        /// </summary>
        /// <param name="SRC"></param>
        /// <param name="DES"></param>
        /// <returns></returns>
        public bool CopyList(DataArray SRC, DataArray DES)
        {

            DES.state = SRC.state;
            DES.flor = SRC.flor;
            DES.name = SRC.name;
            DES.GirType = SRC.GirType;
            DES.stirrup = SRC.stirrup;
            DES.captay = SRC.captay;
            DES.Tsuriage = SRC.Tsuriage;
            DES.GirListUtitugi = SRC.GirListUtitugi;

			DES.bEtcList = SRC.bEtcList;
			DES.EtcListID = SRC.EtcListID;


			DES.LastEditTime = SRC.LastEditTime;
            for (int sid = 0; sid < 3; sid++)
            {
                if (CopyListSide(SRC, sid, DES, sid) == false) return false;
            }

            return true;
        }
        public bool CopyListSide(DataArray SRC, int source_side, DataArray DES, int destination_side)
        {
            if (source_side < 0 || source_side > 2) return false;
            if (destination_side < 0 || destination_side > 2) return false;

            DES.sideorder[destination_side] = SRC.sideorder[source_side];
            DES.sideorder_list[destination_side] = SRC.sideorder_list[source_side];

            DES.Side[destination_side].BodyWid[c.X] = SRC.Side[source_side].BodyWid[c.X];
            DES.Side[destination_side].BodyWid[c.Y] = SRC.Side[source_side].BodyWid[c.Y];
            DES.Side[destination_side].GridMax[c.X] = SRC.Side[source_side].GridMax[c.X];
            DES.Side[destination_side].GridMax[c.Y] = SRC.Side[source_side].GridMax[c.Y];
            DES.Side[destination_side].HanchiBase = SRC.Side[source_side].HanchiBase;
            DES.Side[destination_side].HanchiDist = SRC.Side[source_side].HanchiDist;
            DES.Side[destination_side].CutOffBase = SRC.Side[source_side].CutOffBase;
            DES.Side[destination_side].CutOffLen[0, 0] = SRC.Side[source_side].CutOffLen[0, 0];
            DES.Side[destination_side].CutOffLen[0, 1] = SRC.Side[source_side].CutOffLen[0, 1];
            DES.Side[destination_side].CutOffLen[1, 0] = SRC.Side[source_side].CutOffLen[1, 0];
            DES.Side[destination_side].CutOffLen[1, 1] = SRC.Side[source_side].CutOffLen[1, 1];
            for (int i = 0; i < c.GIR_LIST_GRID_WID; i++) DES.Side[destination_side].GridWid[i] = SRC.Side[source_side].GridWid[i];
            for (int i = 0; i < c.GIR_LIST_GRID_HI; i++) DES.Side[destination_side].GridHi[i] = SRC.Side[source_side].GridHi[i];

            DES.Side[destination_side].RodMax = SRC.Side[source_side].RodMax;
            for (int r = 0; r < SRC.Side[source_side].RodMax; r++)
            {
                DES.Side[destination_side].Rod[r].Grid[0] = SRC.Side[source_side].Rod[r].Grid[0];
                DES.Side[destination_side].Rod[r].Grid[1] = SRC.Side[source_side].Rod[r].Grid[1];
                DES.Side[destination_side].Rod[r].Dm = SRC.Side[source_side].Rod[r].Dm;
                DES.Side[destination_side].Rod[r].cat = SRC.Side[source_side].Rod[r].cat;
                DES.Side[destination_side].Rod[r].st = SRC.Side[source_side].Rod[r].st;
            }

            DES.Side[destination_side].NakagoMax = SRC.Side[source_side].NakagoMax;
            for (int n = 0; n < SRC.Side[source_side].NakagoMax; n++)
            {
                for (int i = 0; i < 4; i++) DES.Side[destination_side].Nakago[n].rodlist[i] = SRC.Side[source_side].Nakago[n].rodlist[i];
                DES.Side[destination_side].Nakago[n].rodlistmax = SRC.Side[source_side].Nakago[n].rodlistmax;
                DES.Side[destination_side].Nakago[n].type = SRC.Side[source_side].Nakago[n].type;
                DES.Side[destination_side].Nakago[n].Dm = SRC.Side[source_side].Nakago[n].Dm;
                DES.Side[destination_side].Nakago[n].Pitch = SRC.Side[source_side].Nakago[n].Pitch;
                DES.Side[destination_side].Nakago[n].strong = SRC.Side[source_side].Nakago[n].strong;
            }

            DES.Side[destination_side].HabadomeMax = SRC.Side[source_side].HabadomeMax;
            for (int n = 0; n < SRC.Side[source_side].HabadomeMax; n++)
            {
                for (int i = 0; i < 4; i++) DES.Side[destination_side].Habadome[n].rodlist[i] = SRC.Side[source_side].Habadome[n].rodlist[i];
                DES.Side[destination_side].Habadome[n].rodlistmax = SRC.Side[source_side].Habadome[n].rodlistmax;
                DES.Side[destination_side].Habadome[n].type = SRC.Side[source_side].Habadome[n].type;
                DES.Side[destination_side].Habadome[n].Dm = SRC.Side[source_side].Habadome[n].Dm;
                DES.Side[destination_side].Habadome[n].Pitch = SRC.Side[source_side].Habadome[n].Pitch;
                DES.Side[destination_side].Habadome[n].strong = SRC.Side[source_side].Habadome[n].strong;
            }

            DES.Side[destination_side].TsuriageVerticalMax = SRC.Side[source_side].TsuriageVerticalMax;
            for (int n = 0; n < SRC.Side[source_side].TsuriageVerticalMax; n++)
            {
                for (int i = 0; i < 4; i++) DES.Side[destination_side].TsuriageVertical[n].rodlist[i] = SRC.Side[source_side].TsuriageVertical[n].rodlist[i];
                DES.Side[destination_side].TsuriageVertical[n].rodlistmax = SRC.Side[source_side].TsuriageVertical[n].rodlistmax;
                DES.Side[destination_side].TsuriageVertical[n].type = SRC.Side[source_side].TsuriageVertical[n].type;
                DES.Side[destination_side].TsuriageVertical[n].Dm = SRC.Side[source_side].TsuriageVertical[n].Dm;
                DES.Side[destination_side].TsuriageVertical[n].Pitch = SRC.Side[source_side].TsuriageVertical[n].Pitch;
                DES.Side[destination_side].TsuriageVertical[n].strong = SRC.Side[source_side].TsuriageVertical[n].strong;
            }


            DES.Side[destination_side].StrDm = SRC.Side[source_side].StrDm;
            DES.Side[destination_side].StrPitch = SRC.Side[source_side].StrPitch;
            DES.Side[destination_side].StrStrong = SRC.Side[source_side].StrStrong;

            DES.Side[destination_side].Hara.Teityaku.enable = SRC.Side[source_side].Hara.Teityaku.enable;
            DES.Side[destination_side].Hara.Teityaku.L1 = SRC.Side[source_side].Hara.Teityaku.L1;
            DES.Side[destination_side].Hara.Teityaku.length = SRC.Side[source_side].Hara.Teityaku.length;

            DES.Side[destination_side].Tsuriage.mode = SRC.Side[source_side].Tsuriage.mode;
            DES.Side[destination_side].Tsuriage.Strong = SRC.Side[source_side].Tsuriage.Strong;
            DES.Side[destination_side].Tsuriage.Dm = SRC.Side[source_side].Tsuriage.Dm;
            DES.Side[destination_side].Tsuriage.Pitch = SRC.Side[source_side].Tsuriage.Pitch;

            DES.Side[destination_side].StirrupLoPer4.LoPer4 = SRC.Side[source_side].StirrupLoPer4.LoPer4;
            DES.Side[destination_side].StirrupLoPer4.Range = SRC.Side[source_side].StirrupLoPer4.Range;

            StirrupUtitugiPosition.Copy(SRC.Side[source_side].CUtitugi, DES.Side[destination_side].CUtitugi);

            return true;
        }

        //////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
        /// <summary>
        /// リストを比較する
        /// </summary>
        /// <param name="SRC"></param>
        /// <param name="DES"></param>
        /// <returns></returns>
        public bool CompareList(DataArray SRC, DataArray DES)
        {

            if (DES.state != SRC.state) return false;
            if (DES.flor != SRC.flor) return false;
            if (DES.name != SRC.name) return false;
            if (DES.GirType != SRC.GirType) return false;
            if (DES.stirrup != SRC.stirrup) return false;
            if (DES.captay != SRC.captay) return false;
            if (DES.Tsuriage != SRC.Tsuriage) return false;
            if (DES.GirListUtitugi != SRC.GirListUtitugi) return false;
			if (DES.bEtcList != SRC.bEtcList) return false;
			if (DES.EtcListID != SRC.EtcListID) return false;

			for (int sid = 0; sid < 3; sid++)
            {
                if (CompareListSide(SRC, sid, DES, sid) == false) return false;
            }

            return true;
        }
        public bool CompareListSide(DataArray SRC, int source_side, DataArray DES, int destination_side)
        {
            if (source_side < 0 || source_side > 2) return false;
            if (destination_side < 0 || destination_side > 2) return false;

            if (DES.sideorder[destination_side] != SRC.sideorder[source_side]) return false;
            if (DES.sideorder_list[destination_side] != SRC.sideorder_list[source_side]) return false;

            if (DES.Side[destination_side].BodyWid[c.X] != SRC.Side[source_side].BodyWid[c.X]) return false;
            if (DES.Side[destination_side].BodyWid[c.Y] != SRC.Side[source_side].BodyWid[c.Y]) return false;
            if (DES.Side[destination_side].GridMax[c.X] != SRC.Side[source_side].GridMax[c.X]) return false;
            if (DES.Side[destination_side].GridMax[c.Y] != SRC.Side[source_side].GridMax[c.Y]) return false;
            if (DES.Side[destination_side].HanchiBase != SRC.Side[source_side].HanchiBase) return false;
            if (DES.Side[destination_side].HanchiDist != SRC.Side[source_side].HanchiDist) return false;
            if (DES.Side[destination_side].CutOffBase != SRC.Side[source_side].CutOffBase) return false;
            if (DES.Side[destination_side].CutOffLen[0, 0] != SRC.Side[source_side].CutOffLen[0, 0]) return false;
            if (DES.Side[destination_side].CutOffLen[0, 1] != SRC.Side[source_side].CutOffLen[0, 1]) return false;
            if (DES.Side[destination_side].CutOffLen[1, 0] != SRC.Side[source_side].CutOffLen[1, 0]) return false;
            if (DES.Side[destination_side].CutOffLen[1, 1] != SRC.Side[source_side].CutOffLen[1, 1]) return false;
            for (int i = 0; i < c.GIR_LIST_GRID_WID; i++) if (DES.Side[destination_side].GridWid[i] != SRC.Side[source_side].GridWid[i]) return false;
            for (int i = 0; i < c.GIR_LIST_GRID_HI; i++) if (DES.Side[destination_side].GridHi[i] != SRC.Side[source_side].GridHi[i]) return false;

            if (DES.Side[destination_side].RodMax != SRC.Side[source_side].RodMax) return false;
            for (int r = 0; r < SRC.Side[source_side].RodMax; r++)
            {
                if (DES.Side[destination_side].Rod[r].Grid[0] != SRC.Side[source_side].Rod[r].Grid[0]) return false;
                if (DES.Side[destination_side].Rod[r].Grid[1] != SRC.Side[source_side].Rod[r].Grid[1]) return false;
                if (DES.Side[destination_side].Rod[r].Dm != SRC.Side[source_side].Rod[r].Dm) return false;
                if (DES.Side[destination_side].Rod[r].cat != SRC.Side[source_side].Rod[r].cat) return false;
                if (DES.Side[destination_side].Rod[r].st != SRC.Side[source_side].Rod[r].st) return false;
            }

            if (DES.Side[destination_side].NakagoMax != SRC.Side[source_side].NakagoMax) return false;
            for (int n = 0; n < SRC.Side[source_side].NakagoMax; n++)
            {
                for (int i = 0; i < 4; i++) if (DES.Side[destination_side].Nakago[n].rodlist[i] != SRC.Side[source_side].Nakago[n].rodlist[i]) return false;
                if (DES.Side[destination_side].Nakago[n].rodlistmax != SRC.Side[source_side].Nakago[n].rodlistmax) return false;
                if (DES.Side[destination_side].Nakago[n].type != SRC.Side[source_side].Nakago[n].type) return false;
                if (DES.Side[destination_side].Nakago[n].Dm != SRC.Side[source_side].Nakago[n].Dm) return false;
                if (DES.Side[destination_side].Nakago[n].Pitch != SRC.Side[source_side].Nakago[n].Pitch) return false;
                if (DES.Side[destination_side].Nakago[n].strong != SRC.Side[source_side].Nakago[n].strong) return false;
            }

            if (DES.Side[destination_side].HabadomeMax != SRC.Side[source_side].HabadomeMax) return false;
            for (int n = 0; n < SRC.Side[source_side].HabadomeMax; n++)
            {
                for (int i = 0; i < 4; i++) if (DES.Side[destination_side].Habadome[n].rodlist[i] != SRC.Side[source_side].Habadome[n].rodlist[i]) return false;
                if (DES.Side[destination_side].Habadome[n].rodlistmax != SRC.Side[source_side].Habadome[n].rodlistmax) return false;
                if (DES.Side[destination_side].Habadome[n].type != SRC.Side[source_side].Habadome[n].type) return false;
                if (DES.Side[destination_side].Habadome[n].Dm != SRC.Side[source_side].Habadome[n].Dm) return false;
                if (DES.Side[destination_side].Habadome[n].Pitch != SRC.Side[source_side].Habadome[n].Pitch) return false;
                if (DES.Side[destination_side].Habadome[n].strong != SRC.Side[source_side].Habadome[n].strong) return false;
            }

            if (DES.Side[destination_side].TsuriageVerticalMax != SRC.Side[source_side].TsuriageVerticalMax) return false;
            for (int n = 0; n < SRC.Side[source_side].TsuriageVerticalMax; n++)
            {
                for (int i = 0; i < 4; i++) if (DES.Side[destination_side].TsuriageVertical[n].rodlist[i] != SRC.Side[source_side].TsuriageVertical[n].rodlist[i]) return false;
                if (DES.Side[destination_side].TsuriageVertical[n].rodlistmax != SRC.Side[source_side].TsuriageVertical[n].rodlistmax) return false;
                if (DES.Side[destination_side].TsuriageVertical[n].type != SRC.Side[source_side].TsuriageVertical[n].type) return false;
                if (DES.Side[destination_side].TsuriageVertical[n].Dm != SRC.Side[source_side].TsuriageVertical[n].Dm) return false;
                if (DES.Side[destination_side].TsuriageVertical[n].Pitch != SRC.Side[source_side].TsuriageVertical[n].Pitch) return false;
                if (DES.Side[destination_side].TsuriageVertical[n].strong != SRC.Side[source_side].TsuriageVertical[n].strong) return false;
            }

            if (DES.Side[destination_side].StrDm != SRC.Side[source_side].StrDm) return false;
            if (DES.Side[destination_side].StrPitch != SRC.Side[source_side].StrPitch) return false;
            if (DES.Side[destination_side].StrStrong != SRC.Side[source_side].StrStrong) return false;

            if (DES.Side[destination_side].Hara.Teityaku.enable != SRC.Side[source_side].Hara.Teityaku.enable) return false;
            if (DES.Side[destination_side].Hara.Teityaku.L1 != SRC.Side[source_side].Hara.Teityaku.L1) return false;
            if (DES.Side[destination_side].Hara.Teityaku.length != SRC.Side[source_side].Hara.Teityaku.length) return false;

            if (DES.Side[destination_side].Tsuriage.mode != SRC.Side[source_side].Tsuriage.mode) return false;
            if (DES.Side[destination_side].Tsuriage.Strong != SRC.Side[source_side].Tsuriage.Strong) return false;
            if (DES.Side[destination_side].Tsuriage.Dm != SRC.Side[source_side].Tsuriage.Dm) return false;
            if (DES.Side[destination_side].Tsuriage.Pitch != SRC.Side[source_side].Tsuriage.Pitch) return false;

            if (DES.Side[destination_side].StirrupLoPer4.LoPer4 == SRC.Side[source_side].StirrupLoPer4.LoPer4)
            {
                if (DES.Side[destination_side].StirrupLoPer4.LoPer4 == StirrupLoPer4Types.Specification)
                {
                    if (DES.Side[destination_side].StirrupLoPer4.Range != SRC.Side[source_side].StirrupLoPer4.Range) return false;
                }
            }
            else
            {
                return false;
            }

            if (DES.Side[destination_side].CUtitugi.Dansu != SRC.Side[source_side].CUtitugi.Dansu) return false;
            for (int i = 0; i < DES.Side[destination_side].CUtitugi.Dansu; i++) if (DES.Side[destination_side].CUtitugi.PositionH[i] != SRC.Side[source_side].CUtitugi.PositionH[i]) return false;
            if (DES.Side[destination_side].CUtitugi.Distance != SRC.Side[source_side].CUtitugi.Distance) return false;
            if (DES.Side[destination_side].CUtitugi.JointLength != SRC.Side[source_side].CUtitugi.JointLength) return false;

            return true;
        }

        #endregion
        // ↑↑public メソッド ---------------------------------------------------------------------------------------------
        ////////////////////////////////////////////////////////////////////////////////////////////////////////////////////

        // -----------------------------------------------------------------------------------------------------------------
        #region UnDo関連

        private int _iUnDoCount;

        public void StartUnDo()
        {
            _iUnDoCount = 0;
        }

        public void UnDo(int mode, int index)
        {
            if (mode == 0)
            {
                if (_iUnDoCount >= _iUndoMax)
                {
                    for (int i = 0; i < _iUndoMax - 1; i++)
                    {
                        CopyList(_UndoData[i + 1], _UndoData[i]);
                    }
                    CopyList(Data[index], _UndoData[_iUnDoCount - 1]);
                }
                else
                {
                    CopyList(Data[index], _UndoData[_iUnDoCount]);
                    _iUnDoCount++;
                }
            }
            if (mode == 1)
            {
                if (_iUnDoCount <= 0) return;
                CopyList(_UndoData[_iUnDoCount - 1], Data[index]);
                _iUnDoCount--;
            }
        }



        #endregion
        // -----------------------------------------------------------------------------------------------------------------



    }
}
