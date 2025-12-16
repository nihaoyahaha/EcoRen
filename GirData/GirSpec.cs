using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ATSCommon;
using DataReadWrite;

using System.Windows.Forms;
using System.Diagnostics;

namespace GirData
{
	#region enum

	public enum RodStrongKindNameModes { Normal = 0, Extra = 1 }
	public enum RodKinds { D = 1, S = 2, H = 3, U = 4 }
	public enum LapJointDistTypes { NoLapContain = 0, LapContain = 1 }

	//0:Lo/2範囲 1:Lo/4付近 2:柱間 3:柱の中心 4:Lo/4を際から梁背だけ逃げる 5:Lo/6付近
	public enum JointPositionLo4Types { Empty = -1, Lo2 = 0, Lo4 = 1, PilBetween = 2, CenterPil = 3, HariseiNige = 4, Lo6 = 5 }

	//1:腹筋のイモ、0:リャンコ
	public enum HaraModes { Ryanko = 0, Imo = 1 }

	//0:制限あり 1:制限なし
	public enum LengthLimits { Limited = 0, Unlimited = 1 }

	//機械・溶接・特殊継手の材料まるめ 0:10mm単位 1:定尺材（圧接等と同じ）
	public enum MachineMatomeTypes { Centimeter = 0, Scale = 1 }

	public enum CantyPosTypes { Type_2p3Lo = 0, Type_1p2Lo = 1 }

	//内法の分割点 [0]:Lo/4 [1]:Lo/3 [2]:Lo/6 [3]:0.1Lo [4]:0.15Lo [5]:0.3Lo
	public enum GirderPosTypes
	{
		type_1p4Lo = 0,
		type_1p3Lo = 1,
		type_1p6Lo = 2,
		type_0_1Lo = 3,
		type_0_15Lo = 4,
		type_0_3Lo = 5,
		Free = 6
	}

	public enum Teityakubans { Empty = 0, THead = 1, DBHead = 2 }

	public enum GirWidKaburiTypes { Standard = 0, Pil = 1, Pil_Pil = 2, Ground = 3, Ground_Ground = 4, Ground_Pil = 5 }
	public enum GirHiKaburiTypes { Standerd = 0, Ground = 1 }
	public enum BeamHiKaburiTypes { Standerd = 0, Ground = 1 }

	public enum AKYotyouTypes { Normal = 0, Netsuren = 1, TTK = 2 }

	#endregion

	/// <summary>
	/// 梁の仕様のデータクラス
	/// </summary>
	public class GirSpec
	{

		//☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆
		//★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★
		#region 梁の仕様データ

		/// <summary>
		/// コンストラクタ
		/// </summary>
		public GirSpec()
		{
			for (int i = 0; i < c.COUPLER_TYPE_MAX; i++) CouplerType[i] = new CouplerTypeBase();
		}


		public int ReleaseNo; //リリースナンバー

		public class KaburiBase
		{ //かぶり厚さ
			public int Mode; //0:積算 1:施工
			public int Sekisan; //積算用
			public class SekohBase
			{
				public SekohBase()
				{
					GirWid = new int[6];
					GirHight = new KaburiHeight[2] { new KaburiHeight(), new KaburiHeight() };
					BeamHight = new KaburiHeight[2] { new KaburiHeight(), new KaburiHeight() };
				}
				public int[] GirWid; //index= 0:一般 1:片面柱面 2:柱面+柱面 3:片面が土に接す 4:土に接す+土に接す 5:土に接す+柱面
				public KaburiHeight[] GirHight; //index= 0:一般 1:土に接す
				public int BeamWid;
				public KaburiHeight[] BeamHight; //index= 0:一般 1:土に接す
			}
			public SekohBase Sekoh = new SekohBase();
		}
		public KaburiBase Kaburi = new KaburiBase();

		//鉄筋強度、
		public RodDm RodStrong=new RodDm();
		public class AncLenBase : RodDm
		{
			// Rod_Dは8dなど
			public int[] Len_D = new int[12]; //アンカー長さ 500mm など
			public int[] Len_S = new int[12];
			public int[] Len_H = new int[12];
			public int[] Len_U = new int[12];
		}
		public AncLenBase AncLen=new AncLenBase();

		public class MageBase
		{ //折り曲げ基準
			public MageBase()
			{
				int[] iDefault = new int[] { 21, 27, 33, 39, 46, 52, 60, 66, 73, 79, 85, 106 };
				for (int i = 0; i < 12; i++)
				{
					OEMAnchorNobi.rod_D[i] = iDefault[i];
					OEMAnchorNobi.rod_S[i] = iDefault[i];
					OEMAnchorNobi.rod_H[i] = iDefault[i];
					OEMAnchorNobi.rod_U[i] = iDefault[i];
				}

				iDefault = new int[] { 100, 110, 140, 170, 190, 220, 260, 310, 320, 350, 370, 400 };
				for (int i = 0; i < 12; i++)
				{
					OEMHookYotyou.rod_D[i] = iDefault[i];
					OEMHookYotyou.rod_S[i] = iDefault[i];
					OEMHookYotyou.rod_H[i] = iDefault[i];
					OEMHookYotyou.rod_U[i] = iDefault[i];
				}
			}

			public RodDm Mage180 = new RodDm();
			public RodDm Mage135 = new RodDm();
			public RodDm Mage90 = new RodDm();
			public RodDm DaboTanbu = new RodDm();
			public RodDm DaboInside = new RodDm();
			public RodDm HbMage180 = new RodDm();
			public RodDm HbMage135 = new RodDm();
			public RodDm HbMage90 = new RodDm();

			public RodDm OEMAnchorNobi = new RodDm(); //OEMのアンカーのダボ設定
			public RodDm OEMHookYotyou = new RodDm();
		}
		public MageBase Mage = new MageBase();

		public class JointBase
		{
			public JointBase()
			{ //コンストラクタ
				for (int i = 0; i < 5; i++) Dist[i] = new DistBase();
			}

			//継手種類、重ね継手長さ
			public RodDm JointKind = new RodDm();
			public RodDm KasaneNagasa = new RodDm();

			public class JointHoseiBase
			{ //継手の伸びしろ、縮みしろ
				public float AssetsuChijimi;
				public int KikaiNobi;
				public int YousetsuNobi;
			}
			public JointHoseiBase Hosei = new JointHoseiBase();

			public class DistBase
			{ //index= 0:重ね継手 1:圧接 2:機械 3:溶接 4:特殊
				public int len; //mm指定
				public int L1; //d指定
			}
			public DistBase[] Dist = new DistBase[5]; //継手間隔　間隔０mmでイモ 
			//LapのDistタイプ
			public LapJointDistTypes LapJointDistType = LapJointDistTypes.NoLapContain; 

			public class PositionBase
			{
				public class SetBase
				{
					public class PosBase
					{
						public JointPositionLo4Types type; //0:Lo/2範囲 1:Lo/4付近 2:柱間 3:柱の中心 4:Lo/4を際から梁背だけ逃げる 5:Lo/6付近
					}
					public PosBase Uwa = new PosBase();
					public PosBase Shita = new PosBase();
				}
				public SetBase SingleBase = new SetBase();
				public SetBase BetaBase = new SetBase();
				public SetBase Standard = new SetBase();
				public SetBase KobariBase = new SetBase();
				public SetBase KobariStandard = new SetBase();

				public HaraModes HaraMode = HaraModes.Ryanko; //1:腹筋のイモ、0:リャンコ
			}
			public PositionBase Position = new PositionBase();
			public LengthLimits LengthLimitCtrl; //鉄筋の長さ制限 0:制限あり 1:制限なし
			public int LengthLimit; //制限時の制限長さ
			public LengthLimits HARA_LengthLimitCtrl; //鉄筋の長さ制限 0:制限あり 1:制限なし
			public int HARA_LengthLimit; //制限時の制限長さ
			public MachineMatomeTypes MachineMarume; //機械・溶接・特殊継手の材料まるめ 0:10mm単位 1:定尺材（圧接等と同じ）
			public bool MachineEndRodMarume; // if(MachineMarume==1) 機械･溶接・特殊継手が定借財のときのみ、終端鉄筋を丸めるか否か

			public class AssetsuKeitigaiBase
			{
				public enum Modes { TwoSize = 0, Length = 1 }
				public Modes Mode;
				public int Length;
			}
			public AssetsuKeitigaiBase AssetsuKeitigai = new AssetsuKeitigaiBase();

			public int SpanJointLimit = 2000; //Limit未満の働きでは継ぎ手を入れない。
		}
		public JointBase Joint = new JointBase();

		//定着板
		public class TeityakubanBase
		{
			public Teityakubans Teityakuban = Teityakubans.THead;
		}
		public TeityakubanBase Teityakuban = new TeityakubanBase();

		//場所ごとの定着タイプ
		public class AncTypeBase
		{
			public class SetBase
			{
				public class SideBase
				{
					public class PosBase
					{
						/*
						public class OrdarBase
						{
							public int type; //定着タイプ
							public int L1;   //L1定着長さ
							public int L2;   //L2定着長さ
							public int L3;   //L3定着長さ
							public int Nige; //テールの逃げ
						}
						*/
						public TeiOrderBase Primary = new TeiOrderBase();
						public TeiOrderBase Secondary = new TeiOrderBase();
					}
					public PosBase Uwa = new PosBase();
					public PosBase Shita = new PosBase();
				}
				public SideBase Outside = new SideBase();
				public SideBase Inside = new SideBase();
			}
			public SetBase SingleBase = new SetBase();
			public SetBase BetaBase = new SetBase();
			public SetBase Standard = new SetBase();
			public SetBase Hight = new SetBase();
			public SetBase KobariBase = new SetBase();
			public SetBase KobariStandard = new SetBase();
			//SingleBase:独立基礎  //KobariBase:基礎小梁
			//GirBase:ベタ基礎     //KobariStandard:通常階小梁
			//Standard:通常階
			//Hight:最上階
		}
		public AncTypeBase AncType = new AncTypeBase();
		public AncTypeBase AncTypeSecondary = new AncTypeBase();


		public class YotyouTypeBase
		{
			public class SetBase
			{
				public class SideBase
				{
					public class CatBase
					{
						/*
						public class PosBase
						{
							public int Lo_pos; //内法の分割点 [0]:Lo/4 [1]:Lo/3 [2]:Lo/6 [3]:0.1Lo [4]:0.15Lo [5]:0.3Lo
							public int yotyou; //余長
						}
						*/
						public YoOrderBase Side = new YoOrderBase();
						public YoOrderBase Center = new YoOrderBase();
					}
					public CatBase Uwa = new CatBase();
					public CatBase Shita = new CatBase();
				}
				public SideBase Outside = new SideBase();
				public SideBase Inside = new SideBase();
			}
			public SetBase Base = new SetBase();
			public SetBase Standard = new SetBase();
			public SetBase KobariBase = new SetBase();
			public SetBase KobariStandard = new SetBase();
		}
		public YotyouTypeBase YotyouType = new YotyouTypeBase();


		//リストのサイドタイプ適用ルール
		public class ListSideTypeRuleBase
		{
			public bool NearSideCanty = false; //隣接する梁がキャンティだった場合、外端にするか
		}
		public ListSideTypeRuleBase ListSideTypeRule = new ListSideTypeRuleBase();

		//ハンチ交差部
		public class HanchiBase
		{
			public int toIn;
			public int toOut;
		}
		public HanchiBase HanchiTeityaku = new HanchiBase();
		
		//キャンティ
		public class CantyBase
		{
			public class TeityakuBase
			{
				public class SideBase
				{
					public class PosBase
					{
						/*
						public class OrdarBase
						{
							public int type; //定着タイプ
							public int L1;   //L1定着長さ
							public int L2;   //L2定着長さ
							public int L3;   //L3定着長さ
							public int Nige; //テールの逃げ
							public int La;   //La定着長さ
						}
						*/
						public TeiOrderBase Primary = new TeiOrderBase();
						public TeiOrderBase Secondary = new TeiOrderBase();
					}
					public PosBase Uwa = new PosBase();
					public PosBase Shita = new PosBase();
				}
				public SideBase Standard = new SideBase();
				public SideBase Base = new SideBase();
			}
			public TeityakuBase Teityaku = new TeityakuBase();
			public TeityakuBase TeityakuSecondary = new TeityakuBase();
			public class YotyouBase
			{
				public CantyPosTypes Lo_pos; // 0:2/3Lo  1:1/2Lo
				public int yotyou;
			}
			public YotyouBase Yotyou = new YotyouBase();
			public class SentanBase
			{
				public int Nige; //先端部のテールの逃げ
			}
			public SentanBase Sentan = new SentanBase();

			//キャンティの先端ルール
			public class CantiTipsTypeBase
			{
				public CantiTipsTypeBase()
				{
					Up = new DataBase();
					Down = new DataBase();
				}
				public class DataBase
				{
					public CantiTipTypes Type;
					public int ShortLapLength;
				}
				public DataBase Up, Down;
			}
			public CantiTipsTypeBase CantiTipsTypeNormal = new CantiTipsTypeBase();
			public CantiTipsTypeBase CantiTipsTypeFoundation = new CantiTipsTypeBase();

			public int CantiTipKaburiNige; //かぶり厚さからの逃げ

			public CantiHaraTipType HaraTipType;
		}
		public CantyBase Canty = new CantyBase();

		//直定着を許すか
		public class StrateTypeBase
		{
			public bool Anc; //テール指定が０の場合
			public bool YotyouFromPil; //柱からの余長が０の場合
		}
		public StrateTypeBase StrateType = new StrateTypeBase();

		//腹筋
		public class HaraBase
		{
			public class TeityakuBase
			{ //定着
				public class SetBase
				{
					public int L1;
					public int Lenght;
				}
				public SetBase Base = new SetBase();
				public SetBase Standard = new SetBase();
			}
			public TeityakuBase Teityaku = new TeityakuBase();
			public class YotyouBase
			{
				public class SetBase
				{
					public int type;
					public int yotyou;
				}
				public SetBase Base = new SetBase();
				public SetBase Standard = new SetBase();
			}
			public YotyouBase Yotyou = new YotyouBase();
		}
		public HaraBase Hara = new HaraBase();


		//スターラップのデフォルトの形状・打継
		public class StirrupBase
		{
			public int stirrup;
			public int captay;
			public class KeijouBase
			{
				public int type2, type3, type4;
			}
			public KeijouBase Nakago = new KeijouBase();
			public KeijouBase Habadome = new KeijouBase();

			public class MeshCapBase
			{
				public bool Enable = false;
				public int Yotyou = 0;
			}
			public MeshCapBase MeshCap = new MeshCapBase();


			public StirrupUtitugiPosition Utitugi = new StirrupUtitugiPosition();

		}
		public StirrupBase Stirrup = new StirrupBase();

		//段差・芯ずれ
		public class DansaShinzureBase
		{
			public float Base, standard;
		}
		public DansaShinzureBase Dansa = new DansaShinzureBase();
		public DansaShinzureBase Shinzure = new DansaShinzureBase();

		//材料のまるめ
		public class MarumeLenBase
		{
			public int TeishakuDivide;
			public int TeishakuLow;
			public int TeishakuUp;
			public int Anc;
			public bool HatarakiDispMode; // false:アンカー優先 true:働き優先
			public int YotyouTeishaku;
			public int EndRodMarume;
			public int ConstMargin = 100;
		}
		public MarumeLenBase MarumeLen = new MarumeLenBase();

		//鉄筋の種別の出力での呼び名
		public int EnableRodStrongKindName;
		public RodStrongKindNameModes RodStrongKindNameMode = RodStrongKindNameModes.Normal;
		//  Normal
		public class RodStrongKindNameBase
		{
			public string D;
			public string S;
			public string H;
			public string U;
		}
		public RodStrongKindNameBase RodStrongKindName = new RodStrongKindNameBase();
		//  Extra
		public class RodStrongKindNameExtraBase
		{
			public RodStrongKindNameExtraBase()
			{
				int[] RodList = new RodNameList().RodList;
				foreach (RodKinds kind in Enum.GetValues(typeof(RodKinds)))
				{
					foreach (int Dm in RodList)
					{
						DataArray data = new DataArray();
						data.RodKind = kind;
						data.Dm = Dm;
						data.Name = Enum.GetName(typeof(RodKinds), kind);
						Data.Add(data);
					}
				}
				
			}

			public List<DataArray> Data = new List<DataArray>();
			
			public class DataArray
			{
				public RodKinds RodKind;
				public int Dm;
				public string Name;
			}
		}
		public RodStrongKindNameExtraBase RodStrongKindNameExtra = new RodStrongKindNameExtraBase();

		//梁・段取り筋
		public class DandoriBase
		{
			public enum index { FoundationGir = 0, FoundationBeam = 1, NormalGir = 2, NormalBeam = 3 }

			public DandoriBase()
			{
				for (int i = 0; i < Dandori_Data.Length; i++) Dandori_Data[i] = new GirDandoriBase();
				for (int i = 0; i < SlabOsae_Data.Length; i++) SlabOsae_Data[i] = new GirDandoriBase();
			}

			public class GirDandoriBase
			{
				public bool Enable;

				public int Strong; //強度
				public int Dm; //径
				public int LengthDivide; //本数を隔てる長さ
				public int LowNum;
				public int HiNum;

				public int Teityaku; //定着 Nd
				public int LapLen; //継ぎ手長さ
			}
			public GirDandoriBase[] Dandori_Data = new GirDandoriBase[4]; //Data[index]
			public GirDandoriBase[] SlabOsae_Data = new GirDandoriBase[4]; //Data[index]

			public class MarumeBase
			{
				public int LengthDivide; //境界の長さ
				public int LowLen; //まるめ長さ
				public int HiLen; //まるめ長さ
			}
			public MarumeBase Marume = new MarumeBase();

			public int LimitLength; //長さ制限

		}
		public DandoriBase Dandori = new DandoriBase();

		//Lo/4のタイプ 0:内法 1:支持部材芯
		public int LoNormalGirder = 0;
		public int LoNormalBeam = 0;
		public int LoFoundationGirder = 0;
		public int LoFoundationBeam = 0;

		//-------------------------------------------------------------------------------------------------------------

		public bool AkTableEnable; //アイコーテーブルを有効にするか
		public bool bDaboTableWorning = true;
		public bool bDabuHyoujun = false;

		//カプラタイプテーブル
		public class CouplerTypeBase
		{
			public CouplerTypeBase()
			{
				for (int i = 0; i < 4; i++) DaboType[i] = new DaboTypeBase();
			}
			//ダボタイプ
			public class DaboTypeBase
			{
				public int[,] DataIndex = new int[c.ROD_KIND_MAX, c.ROD_KIND_MAX]; //strDm * mainDm
			}
			public DaboTypeBase[] DaboType = new DaboTypeBase[4]; //0:D 1:S 2:H 3:U //0からのインデックスなので注意
		}
		public CouplerTypeBase[] CouplerType = new CouplerTypeBase[c.COUPLER_TYPE_MAX];

		public CouplerType MachineJointCouplerType; //機械継手のカプラタイプ 0:未使用 1:エース 2:エポック 3:ボルトップス 4:トップスジョイント

		//--------------------------------------------------------------------------------------------------------------
		//ふかし
		public class FukashiBase
		{
			public class TeityakuBase
			{
				public int L1; //主筋の支持部材への定着
				public int L2; //主筋の梁へのアンカー定着
				public int L3; //スターラップの梁への定着
				public int L4; //腹筋の支持部材への
				public int Nige; //アンカーを下ろす場合の逃げ
			}
			public TeityakuBase Teityaku = new TeityakuBase();
			public class JointBase
			{
				public int ShukinJointType; //主筋の継手タイプ
				public int HaraJointType; //腹筋の継手タイプ
				public int JointMaxLen; //指定以上の長さになる場合は継手を設ける
			}
			public JointBase Joint = new JointBase();
		}
		public FukashiBase Fukashi = new FukashiBase();

		//--------------------------------------------------------------------------------------------------------------
		//PC継ぎ手位置
		public PCSpec CPCSpec = new PCSpec();

		/// <summary>
		/// ネジ・在来
		/// </summary>
		public class NejiZairaiClass
		{
			public List<DataArray> Datas = new List<DataArray> {
				new DataArray { Strong = RodKinds.D, Dm = 10 },
				new DataArray { Strong = RodKinds.D, Dm = 13 },
				new DataArray { Strong = RodKinds.D, Dm = 16 },
				new DataArray { Strong = RodKinds.D, Dm = 19 },
				new DataArray { Strong = RodKinds.D, Dm = 22 },
				new DataArray { Strong = RodKinds.D, Dm = 25 },
				new DataArray { Strong = RodKinds.D, Dm = 29 },
				new DataArray { Strong = RodKinds.D, Dm = 32 },
				new DataArray { Strong = RodKinds.D, Dm = 35 },
				new DataArray { Strong = RodKinds.D, Dm = 38 },
				new DataArray { Strong = RodKinds.D, Dm = 41 },
				new DataArray { Strong = RodKinds.D, Dm = 51 },

				new DataArray { Strong = RodKinds.S, Dm = 10 },
				new DataArray { Strong = RodKinds.S, Dm = 13 },
				new DataArray { Strong = RodKinds.S, Dm = 16 },
				new DataArray { Strong = RodKinds.S, Dm = 19 },
				new DataArray { Strong = RodKinds.S, Dm = 22 },
				new DataArray { Strong = RodKinds.S, Dm = 25 },
				new DataArray { Strong = RodKinds.S, Dm = 29 },
				new DataArray { Strong = RodKinds.S, Dm = 32 },
				new DataArray { Strong = RodKinds.S, Dm = 35 },
				new DataArray { Strong = RodKinds.S, Dm = 38 },
				new DataArray { Strong = RodKinds.S, Dm = 41 },
				new DataArray { Strong = RodKinds.S, Dm = 51 },

				new DataArray { Strong = RodKinds.H, Dm = 10 },
				new DataArray { Strong = RodKinds.H, Dm = 13 },
				new DataArray { Strong = RodKinds.H, Dm = 16 },
				new DataArray { Strong = RodKinds.H, Dm = 19 },
				new DataArray { Strong = RodKinds.H, Dm = 22 },
				new DataArray { Strong = RodKinds.H, Dm = 25 },
				new DataArray { Strong = RodKinds.H, Dm = 29 },
				new DataArray { Strong = RodKinds.H, Dm = 32 },
				new DataArray { Strong = RodKinds.H, Dm = 35 },
				new DataArray { Strong = RodKinds.H, Dm = 38 },
				new DataArray { Strong = RodKinds.H, Dm = 41 },
				new DataArray { Strong = RodKinds.H, Dm = 51 },

				new DataArray { Strong = RodKinds.U, Dm = 10 },
				new DataArray { Strong = RodKinds.U, Dm = 13 },
				new DataArray { Strong = RodKinds.U, Dm = 16 },
				new DataArray { Strong = RodKinds.U, Dm = 19 },
				new DataArray { Strong = RodKinds.U, Dm = 22 },
				new DataArray { Strong = RodKinds.U, Dm = 25 },
				new DataArray { Strong = RodKinds.U, Dm = 29 },
				new DataArray { Strong = RodKinds.U, Dm = 32 },
				new DataArray { Strong = RodKinds.U, Dm = 35 },
				new DataArray { Strong = RodKinds.U, Dm = 38 },
				new DataArray { Strong = RodKinds.U, Dm = 41 },
				new DataArray { Strong = RodKinds.U, Dm = 51 }
			};

			public class DataArray
			{
				public int Dm;
				public RodKinds Strong;
				public NejiZairais NejiZairai;
			}

			public NejiZairais GetNejiZairais(RodKinds Strong, int Dm)
			{
				var res = Datas.Find(d => d.Strong == Strong && d.Dm == Dm);
				if (res == null) throw new ApplicationException("GetNejiZairai:データが見つかりません。");
				return res.NejiZairai;
			}
		}
		public NejiZairaiClass CNejiZairai = new NejiZairaiClass();

		#endregion

		//☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆
		//★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★☆★

		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// ↓↓↓
		#region // public メソッド


		#region ファイル読み書き
		public bool ReadSpec(string Filename)
		{
			#region 本体
			int co = 0; int coupler = 0, strong = 0, stir = 0, main = 0;
			int Dm = 0; RodKinds RodKind = RodKinds.D;
			DataRead DR = new DataRead();
			if (DR.Open(Filename) == false)
			{
				return false;
			}

			string name,str; int num; float fnum;
			while (DR.dRead(out name, out str, out num, out fnum))
			{

				if (name == "ReleaseNo") ReleaseNo = num;

				if (name == "KaburiMode") Kaburi.Mode = num;
				if (name == "KaburiSekisan") Kaburi.Sekisan = num;
				if (name == "count") co = num;
				if (name == "KaburiSekohGirWid") Kaburi.Sekoh.GirWid[co] = num;
				if (name == "KaburiSekohGirHight") Kaburi.Sekoh.GirHight[co].Value = num;
				if (name == "KaburiSekohGirHightLow") Kaburi.Sekoh.GirHight[co].Low = num;

				if (name == "KaburiSekohBeamWid") Kaburi.Sekoh.BeamWid = num;
				if (name == "KaburiSekohBeamHight") Kaburi.Sekoh.BeamHight[co].Value = num;
				if (name == "KaburiSekohBeamHightLow") Kaburi.Sekoh.BeamHight[co].Low = num;

				if (name == "RodStrongD") RodStrong.rod_D[co] = num;
				if (name == "RodStrongS") RodStrong.rod_S[co] = num;
				if (name == "RodStrongH") RodStrong.rod_H[co] = num;
				if (name == "RodStrongU") RodStrong.rod_U[co] = num;
				if (name == "RodJointD") Joint.JointKind.rod_D[co] = num;
				if (name == "RodJointS") Joint.JointKind.rod_S[co] = num;
				if (name == "RodJointH") Joint.JointKind.rod_H[co] = num;
				if (name == "RodJointU") Joint.JointKind.rod_U[co] = num;
				if (name == "KsaneNagasaD") Joint.KasaneNagasa.rod_D[co] = num;
				if (name == "KsaneNagasaS") Joint.KasaneNagasa.rod_S[co] = num;
				if (name == "KsaneNagasaH") Joint.KasaneNagasa.rod_H[co] = num;
				if (name == "KsaneNagasaU") Joint.KasaneNagasa.rod_U[co] = num;
				if (name == "AssetsuChijimi") Joint.Hosei.AssetsuChijimi = fnum;
				if (name == "KikaiNobi") Joint.Hosei.KikaiNobi = num;
				if (name == "YousetsuNobi") Joint.Hosei.YousetsuNobi = num;
				if (name == "JointDistL1") Joint.Dist[co].L1 = num;
				if (name == "JointDistLen") Joint.Dist[co].len = num;

				if (name == "LadDistType") Joint.LapJointDistType = (LapJointDistTypes)num;

				if (name == "LengthLimitCtrl") Joint.LengthLimitCtrl = (LengthLimits)num;
				if (name == "LengthLimit") Joint.LengthLimit = num;
				if (name == "MachineMarume") Joint.MachineMarume = (MachineMatomeTypes)num;
				if (name == "MachineEndRodMarume") Joint.MachineEndRodMarume = num != 0;

				if (name == "HaraLengthLimitCtrl") Joint.HARA_LengthLimitCtrl = (LengthLimits)num;
				if (name == "HaraLengthLimit") Joint.HARA_LengthLimit = num;

				if (name == "AssetsuKeitigaiMode") Joint.AssetsuKeitigai.Mode = (JointBase.AssetsuKeitigaiBase.Modes)num;
				if (name == "AssetsuKeitigaiLength") Joint.AssetsuKeitigai.Length = num;
				if (name == "JointPosSBaShita") Joint.Position.SingleBase.Shita.type = (JointPositionLo4Types)num;
				if (name == "JointPosSBaUwa") Joint.Position.SingleBase.Uwa.type = (JointPositionLo4Types)num;
				if (name == "JointPosBBaShita") Joint.Position.BetaBase.Shita.type = (JointPositionLo4Types)num;
				if (name == "JointPosBBaUwa") Joint.Position.BetaBase.Uwa.type = (JointPositionLo4Types)num;
				if (name == "JointPosStdShita") Joint.Position.Standard.Shita.type = (JointPositionLo4Types)num;
				if (name == "JointPosStdUwa") Joint.Position.Standard.Uwa.type = (JointPositionLo4Types)num;
				if (name == "JointPosKBaShita") Joint.Position.KobariBase.Shita.type = (JointPositionLo4Types)num;
				if (name == "JointPosKBaUwa") Joint.Position.KobariBase.Uwa.type = (JointPositionLo4Types)num;
				if (name == "JointPosKStdShita") Joint.Position.KobariStandard.Shita.type = (JointPositionLo4Types)num;
				if (name == "JointPosKStdUwa") Joint.Position.KobariStandard.Uwa.type = (JointPositionLo4Types)num;
				if (name == "JointSpanJointLimit") Joint.SpanJointLimit = num;

				if (name == "Mage180D") Mage.Mage180.rod_D[co] = num;
				if (name == "Mage180S") Mage.Mage180.rod_S[co] = num;
				if (name == "Mage180H") Mage.Mage180.rod_H[co] = num;
				if (name == "Mage180U") Mage.Mage180.rod_U[co] = num;
				if (name == "Mage135D") Mage.Mage135.rod_D[co] = num;
				if (name == "Mage135S") Mage.Mage135.rod_S[co] = num;
				if (name == "Mage135H") Mage.Mage135.rod_H[co] = num;
				if (name == "Mage135U") Mage.Mage135.rod_U[co] = num;
				if (name == "Mage90D") Mage.Mage90.rod_D[co] = num;
				if (name == "Mage90S") Mage.Mage90.rod_S[co] = num;
				if (name == "Mage90H") Mage.Mage90.rod_H[co] = num;
				if (name == "Mage90U") Mage.Mage90.rod_U[co] = num;

				if (name == "HbMage180D") Mage.HbMage180.rod_D[co] = num;
				if (name == "HbMage180S") Mage.HbMage180.rod_S[co] = num;
				if (name == "HbMage180H") Mage.HbMage180.rod_H[co] = num;
				if (name == "HbMage180U") Mage.HbMage180.rod_U[co] = num;
				if (name == "HbMage135D") Mage.HbMage135.rod_D[co] = num;
				if (name == "HbMage135S") Mage.HbMage135.rod_S[co] = num;
				if (name == "HbMage135H") Mage.HbMage135.rod_H[co] = num;
				if (name == "HbMage135U") Mage.HbMage135.rod_U[co] = num;
				if (name == "HbMage90D") Mage.HbMage90.rod_D[co] = num;
				if (name == "HbMage90S") Mage.HbMage90.rod_S[co] = num;
				if (name == "HbMage90H") Mage.HbMage90.rod_H[co] = num;
				if (name == "HbMage90U") Mage.HbMage90.rod_U[co] = num;

				if (name == "AncLenD") AncLen.rod_D[co] = num;
				if (name == "AncLenS") AncLen.rod_S[co] = num;
				if (name == "AncLenH") AncLen.rod_H[co] = num;
				if (name == "AncLenU") AncLen.rod_U[co] = num;
				if (name == "AncLenLenD") AncLen.Len_D[co] = num;
				if (name == "AncLenLenS") AncLen.Len_S[co] = num;
				if (name == "AncLenLenH") AncLen.Len_H[co] = num;
				if (name == "AncLenLenU") AncLen.Len_U[co] = num;

				if (name == "DaboTanbuD") Mage.DaboTanbu.rod_D[co] = num;
				if (name == "DaboTanbuS") Mage.DaboTanbu.rod_S[co] = num;
				if (name == "DaboTanbuH") Mage.DaboTanbu.rod_H[co] = num;
				if (name == "DaboTanbuU") Mage.DaboTanbu.rod_U[co] = num;
				if (name == "DaboInsideD") Mage.DaboInside.rod_D[co] = num;
				if (name == "DaboInsideS") Mage.DaboInside.rod_S[co] = num;
				if (name == "DaboInsideH") Mage.DaboInside.rod_H[co] = num;
				if (name == "DaboInsideU") Mage.DaboInside.rod_U[co] = num;

				if (name == "OEMAnchorDaboD") Mage.OEMAnchorNobi.rod_D[co] = num;
				if (name == "OEMAnchorDaboS") Mage.OEMAnchorNobi.rod_S[co] = num;
				if (name == "OEMAnchorDaboH") Mage.OEMAnchorNobi.rod_H[co] = num;
				if (name == "OEMAnchorDaboU") Mage.OEMAnchorNobi.rod_U[co] = num;

				if (name == "OEMHookYotyouD") Mage.OEMHookYotyou.rod_D[co] = num;
				if (name == "OEMHookYotyouS") Mage.OEMHookYotyou.rod_S[co] = num;
				if (name == "OEMHookYotyouH") Mage.OEMHookYotyou.rod_H[co] = num;
				if (name == "OEMHookYotyouU") Mage.OEMHookYotyou.rod_U[co] = num;

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				// 定着板
				if (name == "Teityakuban_Teityakuban") Teityakuban.Teityakuban = (Teityakubans)num;


				//////////////////////////////////////////////////////////////////////////////////////////
				//アンカー
				//独立基礎

				#region Primary

				if (name == "AncSBaOutUwaPriType") AncType.SingleBase.Outside.Uwa.Primary.type = num;
				if (name == "AncSBaOutUwaPriL1") AncType.SingleBase.Outside.Uwa.Primary.L1 = num;
				if (name == "AncSBaOutUwaPriL2") AncType.SingleBase.Outside.Uwa.Primary.L2 = num;
				if (name == "AncSBaOutUwaPriL3") AncType.SingleBase.Outside.Uwa.Primary.L3 = num;
				if (name == "AncSBaOutUwaPriLa") AncType.SingleBase.Outside.Uwa.Primary.La = num;
				if (name == "AncSBaOutUwaPriNige") AncType.SingleBase.Outside.Uwa.Primary.Nige = num;
				if (name == "AncSBaOutUwaPriNigeType") AncType.SingleBase.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSBaOutUwaSecType") AncType.SingleBase.Outside.Uwa.Secondary.type = num;
				if (name == "AncSBaOutUwaSecL1") AncType.SingleBase.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncSBaOutUwaSecL2") AncType.SingleBase.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncSBaOutUwaSecL3") AncType.SingleBase.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncSBaOutUwaSecLa") AncType.SingleBase.Outside.Uwa.Secondary.La = num;
				if (name == "AncSBaOutUwaSecNige") AncType.SingleBase.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncSBaOutUwaSecNigeType") AncType.SingleBase.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSBaOutShitaPriType") AncType.SingleBase.Outside.Shita.Primary.type = num;
				if (name == "AncSBaOutShitaPriL1") AncType.SingleBase.Outside.Shita.Primary.L1 = num;
				if (name == "AncSBaOutShitaPriL2") AncType.SingleBase.Outside.Shita.Primary.L2 = num;
				if (name == "AncSBaOutShitaPriL3") AncType.SingleBase.Outside.Shita.Primary.L3 = num;
				if (name == "AncSBaOutShitaPriLa") AncType.SingleBase.Outside.Shita.Primary.La = num;
				if (name == "AncSBaOutShitaPriNige") AncType.SingleBase.Outside.Shita.Primary.Nige = num;
				if (name == "AncSBaOutShitaPriNigeType") AncType.SingleBase.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSBaOutShitaSecType") AncType.SingleBase.Outside.Shita.Secondary.type = num;
				if (name == "AncSBaOutShitaSecL1") AncType.SingleBase.Outside.Shita.Secondary.L1 = num;
				if (name == "AncSBaOutShitaSecL2") AncType.SingleBase.Outside.Shita.Secondary.L2 = num;
				if (name == "AncSBaOutShitaSecL3") AncType.SingleBase.Outside.Shita.Secondary.L3 = num;
				if (name == "AncSBaOutShitaSecLa") AncType.SingleBase.Outside.Shita.Secondary.La = num;
				if (name == "AncSBaOutShitaSecNige") AncType.SingleBase.Outside.Shita.Secondary.Nige = num;
				if (name == "AncSBaOutShitaSecNigeType") AncType.SingleBase.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSBaInUwaPriType") AncType.SingleBase.Inside.Uwa.Primary.type = num;
				if (name == "AncSBaInUwaPriL1") AncType.SingleBase.Inside.Uwa.Primary.L1 = num;
				if (name == "AncSBaInUwaPriL2") AncType.SingleBase.Inside.Uwa.Primary.L2 = num;
				if (name == "AncSBaInUwaPriL3") AncType.SingleBase.Inside.Uwa.Primary.L3 = num;
				if (name == "AncSBaInUwaPriLa") AncType.SingleBase.Inside.Uwa.Primary.La = num;
				if (name == "AncSBaInUwaPriNige") AncType.SingleBase.Inside.Uwa.Primary.Nige = num;
				if (name == "AncSBaInUwaPriNigeType") AncType.SingleBase.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSBaInUwaSecType") AncType.SingleBase.Inside.Uwa.Secondary.type = num;
				if (name == "AncSBaInUwaSecL1") AncType.SingleBase.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncSBaInUwaSecL2") AncType.SingleBase.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncSBaInUwaSecL3") AncType.SingleBase.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncSBaInUwaSecLa") AncType.SingleBase.Inside.Uwa.Secondary.La = num;
				if (name == "AncSBaInUwaSecNige") AncType.SingleBase.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncSBaInUwaSecNigeType") AncType.SingleBase.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSBaInShitaPriType") AncType.SingleBase.Inside.Shita.Primary.type = num;
				if (name == "AncSBaInShitaPriL1") AncType.SingleBase.Inside.Shita.Primary.L1 = num;
				if (name == "AncSBaInShitaPriL2") AncType.SingleBase.Inside.Shita.Primary.L2 = num;
				if (name == "AncSBaInShitaPriL3") AncType.SingleBase.Inside.Shita.Primary.L3 = num;
				if (name == "AncSBaInShitaPriLa") AncType.SingleBase.Inside.Shita.Primary.La = num;
				if (name == "AncSBaInShitaPriNige") AncType.SingleBase.Inside.Shita.Primary.Nige = num;
				if (name == "AncSBaInShitaPriNigeType") AncType.SingleBase.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSBaInShitaSecType") AncType.SingleBase.Inside.Shita.Secondary.type = num;
				if (name == "AncSBaInShitaSecL1") AncType.SingleBase.Inside.Shita.Secondary.L1 = num;
				if (name == "AncSBaInShitaSecL2") AncType.SingleBase.Inside.Shita.Secondary.L2 = num;
				if (name == "AncSBaInShitaSecL3") AncType.SingleBase.Inside.Shita.Secondary.L3 = num;
				if (name == "AncSBaInShitaSecLa") AncType.SingleBase.Inside.Shita.Secondary.La = num;
				if (name == "AncSBaInShitaSecNige") AncType.SingleBase.Inside.Shita.Secondary.Nige = num;
				if (name == "AncSBaInShitaSecNigeType") AncType.SingleBase.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				//ベタ基礎
				if (name == "AncBBaOutUwaPriType") AncType.BetaBase.Outside.Uwa.Primary.type = num;
				if (name == "AncBBaOutUwaPriL1") AncType.BetaBase.Outside.Uwa.Primary.L1 = num;
				if (name == "AncBBaOutUwaPriL2") AncType.BetaBase.Outside.Uwa.Primary.L2 = num;
				if (name == "AncBBaOutUwaPriL3") AncType.BetaBase.Outside.Uwa.Primary.L3 = num;
				if (name == "AncBBaOutUwaPriLa") AncType.BetaBase.Outside.Uwa.Primary.La = num;
				if (name == "AncBBaOutUwaPriNige") AncType.BetaBase.Outside.Uwa.Primary.Nige = num;
				if (name == "AncBBaOutUwaPriNigeType") AncType.BetaBase.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncBBaOutUwaSecType") AncType.BetaBase.Outside.Uwa.Secondary.type = num;
				if (name == "AncBBaOutUwaSecL1") AncType.BetaBase.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncBBaOutUwaSecL2") AncType.BetaBase.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncBBaOutUwaSecL3") AncType.BetaBase.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncBBaOutUwaSecLa") AncType.BetaBase.Outside.Uwa.Secondary.La = num;
				if (name == "AncBBaOutUwaSecNige") AncType.BetaBase.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncBBaOutUwaSecNigeType") AncType.BetaBase.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncBBaOutShitaPriType") AncType.BetaBase.Outside.Shita.Primary.type = num;
				if (name == "AncBBaOutShitaPriL1") AncType.BetaBase.Outside.Shita.Primary.L1 = num;
				if (name == "AncBBaOutShitaPriL2") AncType.BetaBase.Outside.Shita.Primary.L2 = num;
				if (name == "AncBBaOutShitaPriL3") AncType.BetaBase.Outside.Shita.Primary.L3 = num;
				if (name == "AncBBaOutShitaPriLa") AncType.BetaBase.Outside.Shita.Primary.La = num;
				if (name == "AncBBaOutShitaPriNige") AncType.BetaBase.Outside.Shita.Primary.Nige = num;
				if (name == "AncBBaOutShitaPriNigeType") AncType.BetaBase.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncBBaOutShitaSecType") AncType.BetaBase.Outside.Shita.Secondary.type = num;
				if (name == "AncBBaOutShitaSecL1") AncType.BetaBase.Outside.Shita.Secondary.L1 = num;
				if (name == "AncBBaOutShitaSecL2") AncType.BetaBase.Outside.Shita.Secondary.L2 = num;
				if (name == "AncBBaOutShitaSecL3") AncType.BetaBase.Outside.Shita.Secondary.L3 = num;
				if (name == "AncBBaOutShitaSecLa") AncType.BetaBase.Outside.Shita.Secondary.La = num;
				if (name == "AncBBaOutShitaSecNige") AncType.BetaBase.Outside.Shita.Secondary.Nige = num;
				if (name == "AncBBaOutShitaSecNigeType") AncType.BetaBase.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncBBaInUwaPriType") AncType.BetaBase.Inside.Uwa.Primary.type = num;
				if (name == "AncBBaInUwaPriL1") AncType.BetaBase.Inside.Uwa.Primary.L1 = num;
				if (name == "AncBBaInUwaPriL2") AncType.BetaBase.Inside.Uwa.Primary.L2 = num;
				if (name == "AncBBaInUwaPriL3") AncType.BetaBase.Inside.Uwa.Primary.L3 = num;
				if (name == "AncBBaInUwaPriLa") AncType.BetaBase.Inside.Uwa.Primary.La = num;
				if (name == "AncBBaInUwaPriNige") AncType.BetaBase.Inside.Uwa.Primary.Nige = num;
				if (name == "AncBBaInUwaPriNigeType") AncType.BetaBase.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncBBaInUwaSecType") AncType.BetaBase.Inside.Uwa.Secondary.type = num;
				if (name == "AncBBaInUwaSecL1") AncType.BetaBase.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncBBaInUwaSecL2") AncType.BetaBase.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncBBaInUwaSecL3") AncType.BetaBase.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncBBaInUwaSecLa") AncType.BetaBase.Inside.Uwa.Secondary.La = num;
				if (name == "AncBBaInUwaSecNige") AncType.BetaBase.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncBBaInUwaSecNigeType") AncType.BetaBase.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncBBaInShitaPriType") AncType.BetaBase.Inside.Shita.Primary.type = num;
				if (name == "AncBBaInShitaPriL1") AncType.BetaBase.Inside.Shita.Primary.L1 = num;
				if (name == "AncBBaInShitaPriL2") AncType.BetaBase.Inside.Shita.Primary.L2 = num;
				if (name == "AncBBaInShitaPriL3") AncType.BetaBase.Inside.Shita.Primary.L3 = num;
				if (name == "AncBBaInShitaPriLa") AncType.BetaBase.Inside.Shita.Primary.La = num;
				if (name == "AncBBaInShitaPriNige") AncType.BetaBase.Inside.Shita.Primary.Nige = num;
				if (name == "AncBBaInShitaPriNigeType") AncType.BetaBase.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncBBaInShitaSecType") AncType.BetaBase.Inside.Shita.Secondary.type = num;
				if (name == "AncBBaInShitaSecL1") AncType.BetaBase.Inside.Shita.Secondary.L1 = num;
				if (name == "AncBBaInShitaSecL2") AncType.BetaBase.Inside.Shita.Secondary.L2 = num;
				if (name == "AncBBaInShitaSecL3") AncType.BetaBase.Inside.Shita.Secondary.L3 = num;
				if (name == "AncBBaInShitaSecLa") AncType.BetaBase.Inside.Shita.Secondary.La = num;
				if (name == "AncBBaInShitaSecNige") AncType.BetaBase.Inside.Shita.Secondary.Nige = num;
				if (name == "AncBBaInShitaSecNigeType") AncType.BetaBase.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				//一般階
				if (name == "AncStdOutUwaPriType") AncType.Standard.Outside.Uwa.Primary.type = num;
				if (name == "AncStdOutUwaPriL1") AncType.Standard.Outside.Uwa.Primary.L1 = num;
				if (name == "AncStdOutUwaPriL2") AncType.Standard.Outside.Uwa.Primary.L2 = num;
				if (name == "AncStdOutUwaPriL3") AncType.Standard.Outside.Uwa.Primary.L3 = num;
				if (name == "AncStdOutUwaPriLa") AncType.Standard.Outside.Uwa.Primary.La = num;
				if (name == "AncStdOutUwaPriNige") AncType.Standard.Outside.Uwa.Primary.Nige = num;
				if (name == "AncStdOutUwaPriNigeType") AncType.Standard.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncStdOutUwaSecType") AncType.Standard.Outside.Uwa.Secondary.type = num;
				if (name == "AncStdOutUwaSecL1") AncType.Standard.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncStdOutUwaSecL2") AncType.Standard.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncStdOutUwaSecL3") AncType.Standard.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncStdOutUwaSecLa") AncType.Standard.Outside.Uwa.Secondary.La = num;
				if (name == "AncStdOutUwaSecNige") AncType.Standard.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncStdOutUwaSecNigeType") AncType.Standard.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncStdOutShitaPriType") AncType.Standard.Outside.Shita.Primary.type = num;
				if (name == "AncStdOutShitaPriL1") AncType.Standard.Outside.Shita.Primary.L1 = num;
				if (name == "AncStdOutShitaPriL2") AncType.Standard.Outside.Shita.Primary.L2 = num;
				if (name == "AncStdOutShitaPriL3") AncType.Standard.Outside.Shita.Primary.L3 = num;
				if (name == "AncStdOutShitaPriLa") AncType.Standard.Outside.Shita.Primary.La = num;
				if (name == "AncStdOutShitaPriNige") AncType.Standard.Outside.Shita.Primary.Nige = num;
				if (name == "AncStdOutShitaPriNigeType") AncType.Standard.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncStdOutShitaSecType") AncType.Standard.Outside.Shita.Secondary.type = num;
				if (name == "AncStdOutShitaSecL1") AncType.Standard.Outside.Shita.Secondary.L1 = num;
				if (name == "AncStdOutShitaSecL2") AncType.Standard.Outside.Shita.Secondary.L2 = num;
				if (name == "AncStdOutShitaSecL3") AncType.Standard.Outside.Shita.Secondary.L3 = num;
				if (name == "AncStdOutShitaSecLa") AncType.Standard.Outside.Shita.Secondary.La = num;
				if (name == "AncStdOutShitaSecNige") AncType.Standard.Outside.Shita.Secondary.Nige = num;
				if (name == "AncStdOutShitaSecNigeType") AncType.Standard.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncStdInUwaPriType") AncType.Standard.Inside.Uwa.Primary.type = num;
				if (name == "AncStdInUwaPriL1") AncType.Standard.Inside.Uwa.Primary.L1 = num;
				if (name == "AncStdInUwaPriL2") AncType.Standard.Inside.Uwa.Primary.L2 = num;
				if (name == "AncStdInUwaPriL3") AncType.Standard.Inside.Uwa.Primary.L3 = num;
				if (name == "AncStdInUwaPriLa") AncType.Standard.Inside.Uwa.Primary.La = num;
				if (name == "AncStdInUwaPriNige") AncType.Standard.Inside.Uwa.Primary.Nige = num;
				if (name == "AncStdInUwaPriNigeType") AncType.Standard.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncStdInUwaSecType") AncType.Standard.Inside.Uwa.Secondary.type = num;
				if (name == "AncStdInUwaSecL1") AncType.Standard.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncStdInUwaSecL2") AncType.Standard.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncStdInUwaSecL3") AncType.Standard.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncStdInUwaSecLa") AncType.Standard.Inside.Uwa.Secondary.La = num;
				if (name == "AncStdInUwaSecNige") AncType.Standard.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncStdInUwaSecNigeType") AncType.Standard.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncStdInShitaPriType") AncType.Standard.Inside.Shita.Primary.type = num;
				if (name == "AncStdInShitaPriL1") AncType.Standard.Inside.Shita.Primary.L1 = num;
				if (name == "AncStdInShitaPriL2") AncType.Standard.Inside.Shita.Primary.L2 = num;
				if (name == "AncStdInShitaPriL3") AncType.Standard.Inside.Shita.Primary.L3 = num;
				if (name == "AncStdInShitaPriLa") AncType.Standard.Inside.Shita.Primary.La = num;
				if (name == "AncStdInShitaPriNige") AncType.Standard.Inside.Shita.Primary.Nige = num;
				if (name == "AncStdInShitaPriNigeType") AncType.Standard.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncStdInShitaSecType") AncType.Standard.Inside.Shita.Secondary.type = num;
				if (name == "AncStdInShitaSecL1") AncType.Standard.Inside.Shita.Secondary.L1 = num;
				if (name == "AncStdInShitaSecL2") AncType.Standard.Inside.Shita.Secondary.L2 = num;
				if (name == "AncStdInShitaSecL3") AncType.Standard.Inside.Shita.Secondary.L3 = num;
				if (name == "AncStdInShitaSecLa") AncType.Standard.Inside.Shita.Secondary.La = num;
				if (name == "AncStdInShitaSecNige") AncType.Standard.Inside.Shita.Secondary.Nige = num;
				if (name == "AncStdInShitaSecNigeType") AncType.Standard.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				//最上階
				if (name == "AncHiOutUwaPriType") AncType.Hight.Outside.Uwa.Primary.type = num;
				if (name == "AncHiOutUwaPriL1") AncType.Hight.Outside.Uwa.Primary.L1 = num;
				if (name == "AncHiOutUwaPriL2") AncType.Hight.Outside.Uwa.Primary.L2 = num;
				if (name == "AncHiOutUwaPriL3") AncType.Hight.Outside.Uwa.Primary.L3 = num;
				if (name == "AncHiOutUwaPriLa") AncType.Hight.Outside.Uwa.Primary.La = num;
				if (name == "AncHiOutUwaPriNige") AncType.Hight.Outside.Uwa.Primary.Nige = num;
				if (name == "AncHiOutUwaPriNigeType") AncType.Hight.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncHiOutUwaSecType") AncType.Hight.Outside.Uwa.Secondary.type = num;
				if (name == "AncHiOutUwaSecL1") AncType.Hight.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncHiOutUwaSecL2") AncType.Hight.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncHiOutUwaSecL3") AncType.Hight.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncHiOutUwaSecLa") AncType.Hight.Outside.Uwa.Secondary.La = num;
				if (name == "AncHiOutUwaSecNige") AncType.Hight.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncHiOutUwaSecNigeType") AncType.Hight.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncHiOutShitaPriType") AncType.Hight.Outside.Shita.Primary.type = num;
				if (name == "AncHiOutShitaPriL1") AncType.Hight.Outside.Shita.Primary.L1 = num;
				if (name == "AncHiOutShitaPriL2") AncType.Hight.Outside.Shita.Primary.L2 = num;
				if (name == "AncHiOutShitaPriL3") AncType.Hight.Outside.Shita.Primary.L3 = num;
				if (name == "AncHiOutShitaPriLa") AncType.Hight.Outside.Shita.Primary.La = num;
				if (name == "AncHiOutShitaPriNige") AncType.Hight.Outside.Shita.Primary.Nige = num;
				if (name == "AncHiOutShitaPriNigeType") AncType.Hight.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncHiOutShitaSecType") AncType.Hight.Outside.Shita.Secondary.type = num;
				if (name == "AncHiOutShitaSecL1") AncType.Hight.Outside.Shita.Secondary.L1 = num;
				if (name == "AncHiOutShitaSecL2") AncType.Hight.Outside.Shita.Secondary.L2 = num;
				if (name == "AncHiOutShitaSecL3") AncType.Hight.Outside.Shita.Secondary.L3 = num;
				if (name == "AncHiOutShitaSecLa") AncType.Hight.Outside.Shita.Secondary.La = num;
				if (name == "AncHiOutShitaSecNige") AncType.Hight.Outside.Shita.Secondary.Nige = num;
				if (name == "AncHiOutShitaSecNigeType") AncType.Hight.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncHiInUwaPriType") AncType.Hight.Inside.Uwa.Primary.type = num;
				if (name == "AncHiInUwaPriL1") AncType.Hight.Inside.Uwa.Primary.L1 = num;
				if (name == "AncHiInUwaPriL2") AncType.Hight.Inside.Uwa.Primary.L2 = num;
				if (name == "AncHiInUwaPriL3") AncType.Hight.Inside.Uwa.Primary.L3 = num;
				if (name == "AncHiInUwaPriLa") AncType.Hight.Inside.Uwa.Primary.La = num;
				if (name == "AncHiInUwaPriNige") AncType.Hight.Inside.Uwa.Primary.Nige = num;
				if (name == "AncHiInUwaPriNigeType") AncType.Hight.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncHiInUwaSecType") AncType.Hight.Inside.Uwa.Secondary.type = num;
				if (name == "AncHiInUwaSecL1") AncType.Hight.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncHiInUwaSecL2") AncType.Hight.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncHiInUwaSecL3") AncType.Hight.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncHiInUwaSecLa") AncType.Hight.Inside.Uwa.Secondary.La = num;
				if (name == "AncHiInUwaSecNige") AncType.Hight.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncHiInUwaSecNigeType") AncType.Hight.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncHiInShitaPriType") AncType.Hight.Inside.Shita.Primary.type = num;
				if (name == "AncHiInShitaPriL1") AncType.Hight.Inside.Shita.Primary.L1 = num;
				if (name == "AncHiInShitaPriL2") AncType.Hight.Inside.Shita.Primary.L2 = num;
				if (name == "AncHiInShitaPriL3") AncType.Hight.Inside.Shita.Primary.L3 = num;
				if (name == "AncHiInShitaPriLa") AncType.Hight.Inside.Shita.Primary.La = num;
				if (name == "AncHiInShitaPriNige") AncType.Hight.Inside.Shita.Primary.Nige = num;
				if (name == "AncHiInShitaPriNigeType") AncType.Hight.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncHiInShitaSecType") AncType.Hight.Inside.Shita.Secondary.type = num;
				if (name == "AncHiInShitaSecL1") AncType.Hight.Inside.Shita.Secondary.L1 = num;
				if (name == "AncHiInShitaSecL2") AncType.Hight.Inside.Shita.Secondary.L2 = num;
				if (name == "AncHiInShitaSecL3") AncType.Hight.Inside.Shita.Secondary.L3 = num;
				if (name == "AncHiInShitaSecLa") AncType.Hight.Inside.Shita.Secondary.La = num;
				if (name == "AncHiInShitaSecNige") AncType.Hight.Inside.Shita.Secondary.Nige = num;
				if (name == "AncHiInShitaSecNigeType") AncType.Hight.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				//基礎小梁
				if (name == "AncKBaOutUwaPriType") AncType.KobariBase.Outside.Uwa.Primary.type = num;
				if (name == "AncKBaOutUwaPriL1") AncType.KobariBase.Outside.Uwa.Primary.L1 = num;
				if (name == "AncKBaOutUwaPriL2") AncType.KobariBase.Outside.Uwa.Primary.L2 = num;
				if (name == "AncKBaOutUwaPriL3") AncType.KobariBase.Outside.Uwa.Primary.L3 = num;
				if (name == "AncKBaOutUwaPriLa") AncType.KobariBase.Outside.Uwa.Primary.La = num;
				if (name == "AncKBaOutUwaPriNige") AncType.KobariBase.Outside.Uwa.Primary.Nige = num;
				if (name == "AncKBaOutUwaPriNigeType") AncType.KobariBase.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKBaOutUwaSecType") AncType.KobariBase.Outside.Uwa.Secondary.type = num;
				if (name == "AncKBaOutUwaSecL1") AncType.KobariBase.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncKBaOutUwaSecL2") AncType.KobariBase.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncKBaOutUwaSecL3") AncType.KobariBase.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncKBaOutUwaSecLa") AncType.KobariBase.Outside.Uwa.Secondary.La = num;
				if (name == "AncKBaOutUwaSecNige") AncType.KobariBase.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncKBaOutUwaSecNigeType") AncType.KobariBase.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKBaOutShitaPriType") AncType.KobariBase.Outside.Shita.Primary.type = num;
				if (name == "AncKBaOutShitaPriL1") AncType.KobariBase.Outside.Shita.Primary.L1 = num;
				if (name == "AncKBaOutShitaPriL2") AncType.KobariBase.Outside.Shita.Primary.L2 = num;
				if (name == "AncKBaOutShitaPriL3") AncType.KobariBase.Outside.Shita.Primary.L3 = num;
				if (name == "AncKBaOutShitaPriLa") AncType.KobariBase.Outside.Shita.Primary.La = num;
				if (name == "AncKBaOutShitaPriNige") AncType.KobariBase.Outside.Shita.Primary.Nige = num;
				if (name == "AncKBaOutShitaPriNigeType") AncType.KobariBase.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKBaOutShitaSecType") AncType.KobariBase.Outside.Shita.Secondary.type = num;
				if (name == "AncKBaOutShitaSecL1") AncType.KobariBase.Outside.Shita.Secondary.L1 = num;
				if (name == "AncKBaOutShitaSecL2") AncType.KobariBase.Outside.Shita.Secondary.L2 = num;
				if (name == "AncKBaOutShitaSecL3") AncType.KobariBase.Outside.Shita.Secondary.L3 = num;
				if (name == "AncKBaOutShitaSecLa") AncType.KobariBase.Outside.Shita.Secondary.La = num;
				if (name == "AncKBaOutShitaSecNige") AncType.KobariBase.Outside.Shita.Secondary.Nige = num;
				if (name == "AncKBaOutShitaSecNigeType") AncType.KobariBase.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKBaInUwaPriType") AncType.KobariBase.Inside.Uwa.Primary.type = num;
				if (name == "AncKBaInUwaPriL1") AncType.KobariBase.Inside.Uwa.Primary.L1 = num;
				if (name == "AncKBaInUwaPriL2") AncType.KobariBase.Inside.Uwa.Primary.L2 = num;
				if (name == "AncKBaInUwaPriL3") AncType.KobariBase.Inside.Uwa.Primary.L3 = num;
				if (name == "AncKBaInUwaPriLa") AncType.KobariBase.Inside.Uwa.Primary.La = num;
				if (name == "AncKBaInUwaPriNige") AncType.KobariBase.Inside.Uwa.Primary.Nige = num;
				if (name == "AncKBaInUwaPriNigeType") AncType.KobariBase.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKBaInUwaSecType") AncType.KobariBase.Inside.Uwa.Secondary.type = num;
				if (name == "AncKBaInUwaSecL1") AncType.KobariBase.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncKBaInUwaSecL2") AncType.KobariBase.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncKBaInUwaSecL3") AncType.KobariBase.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncKBaInUwaSecLa") AncType.KobariBase.Inside.Uwa.Secondary.La = num;
				if (name == "AncKBaInUwaSecNige") AncType.KobariBase.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncKBaInUwaSecNigeType") AncType.KobariBase.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKBaInShitaPriType") AncType.KobariBase.Inside.Shita.Primary.type = num;
				if (name == "AncKBaInShitaPriL1") AncType.KobariBase.Inside.Shita.Primary.L1 = num;
				if (name == "AncKBaInShitaPriL2") AncType.KobariBase.Inside.Shita.Primary.L2 = num;
				if (name == "AncKBaInShitaPriL3") AncType.KobariBase.Inside.Shita.Primary.L3 = num;
				if (name == "AncKBaInShitaPriLa") AncType.KobariBase.Inside.Shita.Primary.La = num;
				if (name == "AncKBaInShitaPriNige") AncType.KobariBase.Inside.Shita.Primary.Nige = num;
				if (name == "AncKBaInShitaPriNigeType") AncType.KobariBase.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKBaInShitaSecType") AncType.KobariBase.Inside.Shita.Secondary.type = num;
				if (name == "AncKBaInShitaSecL1") AncType.KobariBase.Inside.Shita.Secondary.L1 = num;
				if (name == "AncKBaInShitaSecL2") AncType.KobariBase.Inside.Shita.Secondary.L2 = num;
				if (name == "AncKBaInShitaSecL3") AncType.KobariBase.Inside.Shita.Secondary.L3 = num;
				if (name == "AncKBaInShitaSecLa") AncType.KobariBase.Inside.Shita.Secondary.La = num;
				if (name == "AncKBaInShitaSecNige") AncType.KobariBase.Inside.Shita.Secondary.Nige = num;
				if (name == "AncKBaInShitaSecNigeType") AncType.KobariBase.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				//一般階小梁
				if (name == "AncKStdOutUwaPriType") AncType.KobariStandard.Outside.Uwa.Primary.type = num;
				if (name == "AncKStdOutUwaPriL1") AncType.KobariStandard.Outside.Uwa.Primary.L1 = num;
				if (name == "AncKStdOutUwaPriL2") AncType.KobariStandard.Outside.Uwa.Primary.L2 = num;
				if (name == "AncKStdOutUwaPriL3") AncType.KobariStandard.Outside.Uwa.Primary.L3 = num;
				if (name == "AncKStdOutUwaPriLa") AncType.KobariStandard.Outside.Uwa.Primary.La = num;
				if (name == "AncKStdOutUwaPriNige") AncType.KobariStandard.Outside.Uwa.Primary.Nige = num;
				if (name == "AncKStdOutUwaPriNigeType") AncType.KobariStandard.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKStdOutUwaSecType") AncType.KobariStandard.Outside.Uwa.Secondary.type = num;
				if (name == "AncKStdOutUwaSecL1") AncType.KobariStandard.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncKStdOutUwaSecL2") AncType.KobariStandard.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncKStdOutUwaSecL3") AncType.KobariStandard.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncKStdOutUwaSecLa") AncType.KobariStandard.Outside.Uwa.Secondary.La = num;
				if (name == "AncKStdOutUwaSecNige") AncType.KobariStandard.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncKStdOutUwaSecNigeType") AncType.KobariStandard.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKStdOutShitaPriType") AncType.KobariStandard.Outside.Shita.Primary.type = num;
				if (name == "AncKStdOutShitaPriL1") AncType.KobariStandard.Outside.Shita.Primary.L1 = num;
				if (name == "AncKStdOutShitaPriL2") AncType.KobariStandard.Outside.Shita.Primary.L2 = num;
				if (name == "AncKStdOutShitaPriL3") AncType.KobariStandard.Outside.Shita.Primary.L3 = num;
				if (name == "AncKStdOutShitaPriLa") AncType.KobariStandard.Outside.Shita.Primary.La = num;
				if (name == "AncKStdOutShitaPriNige") AncType.KobariStandard.Outside.Shita.Primary.Nige = num;
				if (name == "AncKStdOutShitaPriNigeType") AncType.KobariStandard.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKStdOutShitaSecType") AncType.KobariStandard.Outside.Shita.Secondary.type = num;
				if (name == "AncKStdOutShitaSecL1") AncType.KobariStandard.Outside.Shita.Secondary.L1 = num;
				if (name == "AncKStdOutShitaSecL2") AncType.KobariStandard.Outside.Shita.Secondary.L2 = num;
				if (name == "AncKStdOutShitaSecL3") AncType.KobariStandard.Outside.Shita.Secondary.L3 = num;
				if (name == "AncKStdOutShitaSecLa") AncType.KobariStandard.Outside.Shita.Secondary.La = num;
				if (name == "AncKStdOutShitaSecNige") AncType.KobariStandard.Outside.Shita.Secondary.Nige = num;
				if (name == "AncKStdOutShitaSecNigeType") AncType.KobariStandard.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKStdInUwaPriType") AncType.KobariStandard.Inside.Uwa.Primary.type = num;
				if (name == "AncKStdInUwaPriL1") AncType.KobariStandard.Inside.Uwa.Primary.L1 = num;
				if (name == "AncKStdInUwaPriL2") AncType.KobariStandard.Inside.Uwa.Primary.L2 = num;
				if (name == "AncKStdInUwaPriL3") AncType.KobariStandard.Inside.Uwa.Primary.L3 = num;
				if (name == "AncKStdInUwaPriLa") AncType.KobariStandard.Inside.Uwa.Primary.La = num;
				if (name == "AncKStdInUwaPriNige") AncType.KobariStandard.Inside.Uwa.Primary.Nige = num;
				if (name == "AncKStdInUwaPriNigeType") AncType.KobariStandard.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKStdInUwaSecType") AncType.KobariStandard.Inside.Uwa.Secondary.type = num;
				if (name == "AncKStdInUwaSecL1") AncType.KobariStandard.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncKStdInUwaSecL2") AncType.KobariStandard.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncKStdInUwaSecL3") AncType.KobariStandard.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncKStdInUwaSecLa") AncType.KobariStandard.Inside.Uwa.Secondary.La = num;
				if (name == "AncKStdInUwaSecNige") AncType.KobariStandard.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncKStdInUwaSecNigeType") AncType.KobariStandard.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKStdInShitaPriType") AncType.KobariStandard.Inside.Shita.Primary.type = num;
				if (name == "AncKStdInShitaPriL1") AncType.KobariStandard.Inside.Shita.Primary.L1 = num;
				if (name == "AncKStdInShitaPriL2") AncType.KobariStandard.Inside.Shita.Primary.L2 = num;
				if (name == "AncKStdInShitaPriL3") AncType.KobariStandard.Inside.Shita.Primary.L3 = num;
				if (name == "AncKStdInShitaPriLa") AncType.KobariStandard.Inside.Shita.Primary.La = num;
				if (name == "AncKStdInShitaPriNige") AncType.KobariStandard.Inside.Shita.Primary.Nige = num;
				if (name == "AncKStdInShitaPriNigeType") AncType.KobariStandard.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncKStdInShitaSecType") AncType.KobariStandard.Inside.Shita.Secondary.type = num;
				if (name == "AncKStdInShitaSecL1") AncType.KobariStandard.Inside.Shita.Secondary.L1 = num;
				if (name == "AncKStdInShitaSecL2") AncType.KobariStandard.Inside.Shita.Secondary.L2 = num;
				if (name == "AncKStdInShitaSecL3") AncType.KobariStandard.Inside.Shita.Secondary.L3 = num;
				if (name == "AncKStdInShitaSecLa") AncType.KobariStandard.Inside.Shita.Secondary.La = num;
				if (name == "AncKStdInShitaSecNige") AncType.KobariStandard.Inside.Shita.Secondary.Nige = num;
				if (name == "AncKStdInShitaSecNigeType") AncType.KobariStandard.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				#endregion

				#region Secondary

				if (name == "AncSecondarySBaOutUwaPriType") AncTypeSecondary.SingleBase.Outside.Uwa.Primary.type = num;
				if (name == "AncSecondarySBaOutUwaPriL1") AncTypeSecondary.SingleBase.Outside.Uwa.Primary.L1 = num;
				if (name == "AncSecondarySBaOutUwaPriL2") AncTypeSecondary.SingleBase.Outside.Uwa.Primary.L2 = num;
				if (name == "AncSecondarySBaOutUwaPriL3") AncTypeSecondary.SingleBase.Outside.Uwa.Primary.L3 = num;
				if (name == "AncSecondarySBaOutUwaPriLa") AncTypeSecondary.SingleBase.Outside.Uwa.Primary.La = num;
				if (name == "AncSecondarySBaOutUwaPriNige") AncTypeSecondary.SingleBase.Outside.Uwa.Primary.Nige = num;
				if (name == "AncSecondarySBaOutUwaPriNigeType") AncTypeSecondary.SingleBase.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondarySBaOutUwaSecType") AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.type = num;
				if (name == "AncSecondarySBaOutUwaSecL1") AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondarySBaOutUwaSecL2") AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondarySBaOutUwaSecL3") AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondarySBaOutUwaSecLa") AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.La = num;
				if (name == "AncSecondarySBaOutUwaSecNige") AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondarySBaOutUwaSecNigeType") AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondarySBaOutShitaPriType") AncTypeSecondary.SingleBase.Outside.Shita.Primary.type = num;
				if (name == "AncSecondarySBaOutShitaPriL1") AncTypeSecondary.SingleBase.Outside.Shita.Primary.L1 = num;
				if (name == "AncSecondarySBaOutShitaPriL2") AncTypeSecondary.SingleBase.Outside.Shita.Primary.L2 = num;
				if (name == "AncSecondarySBaOutShitaPriL3") AncTypeSecondary.SingleBase.Outside.Shita.Primary.L3 = num;
				if (name == "AncSecondarySBaOutShitaPriLa") AncTypeSecondary.SingleBase.Outside.Shita.Primary.La = num;
				if (name == "AncSecondarySBaOutShitaPriNige") AncTypeSecondary.SingleBase.Outside.Shita.Primary.Nige = num;
				if (name == "AncSecondarySBaOutShitaPriNigeType") AncTypeSecondary.SingleBase.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondarySBaOutShitaSecType") AncTypeSecondary.SingleBase.Outside.Shita.Secondary.type = num;
				if (name == "AncSecondarySBaOutShitaSecL1") AncTypeSecondary.SingleBase.Outside.Shita.Secondary.L1 = num;
				if (name == "AncSecondarySBaOutShitaSecL2") AncTypeSecondary.SingleBase.Outside.Shita.Secondary.L2 = num;
				if (name == "AncSecondarySBaOutShitaSecL3") AncTypeSecondary.SingleBase.Outside.Shita.Secondary.L3 = num;
				if (name == "AncSecondarySBaOutShitaSecLa") AncTypeSecondary.SingleBase.Outside.Shita.Secondary.La = num;
				if (name == "AncSecondarySBaOutShitaSecNige") AncTypeSecondary.SingleBase.Outside.Shita.Secondary.Nige = num;
				if (name == "AncSecondarySBaOutShitaSecNigeType") AncTypeSecondary.SingleBase.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondarySBaInUwaPriType") AncTypeSecondary.SingleBase.Inside.Uwa.Primary.type = num;
				if (name == "AncSecondarySBaInUwaPriL1") AncTypeSecondary.SingleBase.Inside.Uwa.Primary.L1 = num;
				if (name == "AncSecondarySBaInUwaPriL2") AncTypeSecondary.SingleBase.Inside.Uwa.Primary.L2 = num;
				if (name == "AncSecondarySBaInUwaPriL3") AncTypeSecondary.SingleBase.Inside.Uwa.Primary.L3 = num;
				if (name == "AncSecondarySBaInUwaPriLa") AncTypeSecondary.SingleBase.Inside.Uwa.Primary.La = num;
				if (name == "AncSecondarySBaInUwaPriNige") AncTypeSecondary.SingleBase.Inside.Uwa.Primary.Nige = num;
				if (name == "AncSecondarySBaInUwaPriNigeType") AncTypeSecondary.SingleBase.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondarySBaInUwaSecType") AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.type = num;
				if (name == "AncSecondarySBaInUwaSecL1") AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondarySBaInUwaSecL2") AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondarySBaInUwaSecL3") AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondarySBaInUwaSecLa") AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.La = num;
				if (name == "AncSecondarySBaInUwaSecNige") AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondarySBaInUwaSecNigeType") AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondarySBaInShitaPriType") AncTypeSecondary.SingleBase.Inside.Shita.Primary.type = num;
				if (name == "AncSecondarySBaInShitaPriL1") AncTypeSecondary.SingleBase.Inside.Shita.Primary.L1 = num;
				if (name == "AncSecondarySBaInShitaPriL2") AncTypeSecondary.SingleBase.Inside.Shita.Primary.L2 = num;
				if (name == "AncSecondarySBaInShitaPriL3") AncTypeSecondary.SingleBase.Inside.Shita.Primary.L3 = num;
				if (name == "AncSecondarySBaInShitaPriLa") AncTypeSecondary.SingleBase.Inside.Shita.Primary.La = num;
				if (name == "AncSecondarySBaInShitaPriNige") AncTypeSecondary.SingleBase.Inside.Shita.Primary.Nige = num;
				if (name == "AncSecondarySBaInShitaPriNigeType") AncTypeSecondary.SingleBase.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondarySBaInShitaSecType") AncTypeSecondary.SingleBase.Inside.Shita.Secondary.type = num;
				if (name == "AncSecondarySBaInShitaSecL1") AncTypeSecondary.SingleBase.Inside.Shita.Secondary.L1 = num;
				if (name == "AncSecondarySBaInShitaSecL2") AncTypeSecondary.SingleBase.Inside.Shita.Secondary.L2 = num;
				if (name == "AncSecondarySBaInShitaSecL3") AncTypeSecondary.SingleBase.Inside.Shita.Secondary.L3 = num;
				if (name == "AncSecondarySBaInShitaSecLa") AncTypeSecondary.SingleBase.Inside.Shita.Secondary.La = num;
				if (name == "AncSecondarySBaInShitaSecNige") AncTypeSecondary.SingleBase.Inside.Shita.Secondary.Nige = num;
				if (name == "AncSecondarySBaInShitaSecNigeType") AncTypeSecondary.SingleBase.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				//ベタ基礎
				if (name == "AncSecondaryBBaOutUwaPriType") AncTypeSecondary.BetaBase.Outside.Uwa.Primary.type = num;
				if (name == "AncSecondaryBBaOutUwaPriL1") AncTypeSecondary.BetaBase.Outside.Uwa.Primary.L1 = num;
				if (name == "AncSecondaryBBaOutUwaPriL2") AncTypeSecondary.BetaBase.Outside.Uwa.Primary.L2 = num;
				if (name == "AncSecondaryBBaOutUwaPriL3") AncTypeSecondary.BetaBase.Outside.Uwa.Primary.L3 = num;
				if (name == "AncSecondaryBBaOutUwaPriLa") AncTypeSecondary.BetaBase.Outside.Uwa.Primary.La = num;
				if (name == "AncSecondaryBBaOutUwaPriNige") AncTypeSecondary.BetaBase.Outside.Uwa.Primary.Nige = num;
				if (name == "AncSecondaryBBaOutUwaPriNigeType") AncTypeSecondary.BetaBase.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryBBaOutUwaSecType") AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.type = num;
				if (name == "AncSecondaryBBaOutUwaSecL1") AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondaryBBaOutUwaSecL2") AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondaryBBaOutUwaSecL3") AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondaryBBaOutUwaSecLa") AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.La = num;
				if (name == "AncSecondaryBBaOutUwaSecNige") AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondaryBBaOutUwaSecNigeType") AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryBBaOutShitaPriType") AncTypeSecondary.BetaBase.Outside.Shita.Primary.type = num;
				if (name == "AncSecondaryBBaOutShitaPriL1") AncTypeSecondary.BetaBase.Outside.Shita.Primary.L1 = num;
				if (name == "AncSecondaryBBaOutShitaPriL2") AncTypeSecondary.BetaBase.Outside.Shita.Primary.L2 = num;
				if (name == "AncSecondaryBBaOutShitaPriL3") AncTypeSecondary.BetaBase.Outside.Shita.Primary.L3 = num;
				if (name == "AncSecondaryBBaOutShitaPriLa") AncTypeSecondary.BetaBase.Outside.Shita.Primary.La = num;
				if (name == "AncSecondaryBBaOutShitaPriNige") AncTypeSecondary.BetaBase.Outside.Shita.Primary.Nige = num;
				if (name == "AncSecondaryBBaOutShitaPriNigeType") AncTypeSecondary.BetaBase.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryBBaOutShitaSecType") AncTypeSecondary.BetaBase.Outside.Shita.Secondary.type = num;
				if (name == "AncSecondaryBBaOutShitaSecL1") AncTypeSecondary.BetaBase.Outside.Shita.Secondary.L1 = num;
				if (name == "AncSecondaryBBaOutShitaSecL2") AncTypeSecondary.BetaBase.Outside.Shita.Secondary.L2 = num;
				if (name == "AncSecondaryBBaOutShitaSecL3") AncTypeSecondary.BetaBase.Outside.Shita.Secondary.L3 = num;
				if (name == "AncSecondaryBBaOutShitaSecLa") AncTypeSecondary.BetaBase.Outside.Shita.Secondary.La = num;
				if (name == "AncSecondaryBBaOutShitaSecNige") AncTypeSecondary.BetaBase.Outside.Shita.Secondary.Nige = num;
				if (name == "AncSecondaryBBaOutShitaSecNigeType") AncTypeSecondary.BetaBase.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryBBaInUwaPriType") AncTypeSecondary.BetaBase.Inside.Uwa.Primary.type = num;
				if (name == "AncSecondaryBBaInUwaPriL1") AncTypeSecondary.BetaBase.Inside.Uwa.Primary.L1 = num;
				if (name == "AncSecondaryBBaInUwaPriL2") AncTypeSecondary.BetaBase.Inside.Uwa.Primary.L2 = num;
				if (name == "AncSecondaryBBaInUwaPriL3") AncTypeSecondary.BetaBase.Inside.Uwa.Primary.L3 = num;
				if (name == "AncSecondaryBBaInUwaPriLa") AncTypeSecondary.BetaBase.Inside.Uwa.Primary.La = num;
				if (name == "AncSecondaryBBaInUwaPriNige") AncTypeSecondary.BetaBase.Inside.Uwa.Primary.Nige = num;
				if (name == "AncSecondaryBBaInUwaPriNigeType") AncTypeSecondary.BetaBase.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryBBaInUwaSecType") AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.type = num;
				if (name == "AncSecondaryBBaInUwaSecL1") AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondaryBBaInUwaSecL2") AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondaryBBaInUwaSecL3") AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondaryBBaInUwaSecLa") AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.La = num;
				if (name == "AncSecondaryBBaInUwaSecNige") AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondaryBBaInUwaSecNigeType") AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryBBaInShitaPriType") AncTypeSecondary.BetaBase.Inside.Shita.Primary.type = num;
				if (name == "AncSecondaryBBaInShitaPriL1") AncTypeSecondary.BetaBase.Inside.Shita.Primary.L1 = num;
				if (name == "AncSecondaryBBaInShitaPriL2") AncTypeSecondary.BetaBase.Inside.Shita.Primary.L2 = num;
				if (name == "AncSecondaryBBaInShitaPriL3") AncTypeSecondary.BetaBase.Inside.Shita.Primary.L3 = num;
				if (name == "AncSecondaryBBaInShitaPriLa") AncTypeSecondary.BetaBase.Inside.Shita.Primary.La = num;
				if (name == "AncSecondaryBBaInShitaPriNige") AncTypeSecondary.BetaBase.Inside.Shita.Primary.Nige = num;
				if (name == "AncSecondaryBBaInShitaPriNigeType") AncTypeSecondary.BetaBase.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryBBaInShitaSecType") AncTypeSecondary.BetaBase.Inside.Shita.Secondary.type = num;
				if (name == "AncSecondaryBBaInShitaSecL1") AncTypeSecondary.BetaBase.Inside.Shita.Secondary.L1 = num;
				if (name == "AncSecondaryBBaInShitaSecL2") AncTypeSecondary.BetaBase.Inside.Shita.Secondary.L2 = num;
				if (name == "AncSecondaryBBaInShitaSecL3") AncTypeSecondary.BetaBase.Inside.Shita.Secondary.L3 = num;
				if (name == "AncSecondaryBBaInShitaSecLa") AncTypeSecondary.BetaBase.Inside.Shita.Secondary.La = num;
				if (name == "AncSecondaryBBaInShitaSecNige") AncTypeSecondary.BetaBase.Inside.Shita.Secondary.Nige = num;
				if (name == "AncSecondaryBBaInShitaSecNigeType") AncTypeSecondary.BetaBase.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				//一般階
				if (name == "AncSecondaryStdOutUwaPriType") AncTypeSecondary.Standard.Outside.Uwa.Primary.type = num;
				if (name == "AncSecondaryStdOutUwaPriL1") AncTypeSecondary.Standard.Outside.Uwa.Primary.L1 = num;
				if (name == "AncSecondaryStdOutUwaPriL2") AncTypeSecondary.Standard.Outside.Uwa.Primary.L2 = num;
				if (name == "AncSecondaryStdOutUwaPriL3") AncTypeSecondary.Standard.Outside.Uwa.Primary.L3 = num;
				if (name == "AncSecondaryStdOutUwaPriLa") AncTypeSecondary.Standard.Outside.Uwa.Primary.La = num;
				if (name == "AncSecondaryStdOutUwaPriNige") AncTypeSecondary.Standard.Outside.Uwa.Primary.Nige = num;
				if (name == "AncSecondaryStdOutUwaPriNigeType") AncTypeSecondary.Standard.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryStdOutUwaSecType") AncTypeSecondary.Standard.Outside.Uwa.Secondary.type = num;
				if (name == "AncSecondaryStdOutUwaSecL1") AncTypeSecondary.Standard.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondaryStdOutUwaSecL2") AncTypeSecondary.Standard.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondaryStdOutUwaSecL3") AncTypeSecondary.Standard.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondaryStdOutUwaSecLa") AncTypeSecondary.Standard.Outside.Uwa.Secondary.La = num;
				if (name == "AncSecondaryStdOutUwaSecNige") AncTypeSecondary.Standard.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondaryStdOutUwaSecNigeType") AncTypeSecondary.Standard.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryStdOutShitaPriType") AncTypeSecondary.Standard.Outside.Shita.Primary.type = num;
				if (name == "AncSecondaryStdOutShitaPriL1") AncTypeSecondary.Standard.Outside.Shita.Primary.L1 = num;
				if (name == "AncSecondaryStdOutShitaPriL2") AncTypeSecondary.Standard.Outside.Shita.Primary.L2 = num;
				if (name == "AncSecondaryStdOutShitaPriL3") AncTypeSecondary.Standard.Outside.Shita.Primary.L3 = num;
				if (name == "AncSecondaryStdOutShitaPriLa") AncTypeSecondary.Standard.Outside.Shita.Primary.La = num;
				if (name == "AncSecondaryStdOutShitaPriNige") AncTypeSecondary.Standard.Outside.Shita.Primary.Nige = num;
				if (name == "AncSecondaryStdOutShitaPriNigeType") AncTypeSecondary.Standard.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryStdOutShitaSecType") AncTypeSecondary.Standard.Outside.Shita.Secondary.type = num;
				if (name == "AncSecondaryStdOutShitaSecL1") AncTypeSecondary.Standard.Outside.Shita.Secondary.L1 = num;
				if (name == "AncSecondaryStdOutShitaSecL2") AncTypeSecondary.Standard.Outside.Shita.Secondary.L2 = num;
				if (name == "AncSecondaryStdOutShitaSecL3") AncTypeSecondary.Standard.Outside.Shita.Secondary.L3 = num;
				if (name == "AncSecondaryStdOutShitaSecLa") AncTypeSecondary.Standard.Outside.Shita.Secondary.La = num;
				if (name == "AncSecondaryStdOutShitaSecNige") AncTypeSecondary.Standard.Outside.Shita.Secondary.Nige = num;
				if (name == "AncSecondaryStdOutShitaSecNigeType") AncTypeSecondary.Standard.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryStdInUwaPriType") AncTypeSecondary.Standard.Inside.Uwa.Primary.type = num;
				if (name == "AncSecondaryStdInUwaPriL1") AncTypeSecondary.Standard.Inside.Uwa.Primary.L1 = num;
				if (name == "AncSecondaryStdInUwaPriL2") AncTypeSecondary.Standard.Inside.Uwa.Primary.L2 = num;
				if (name == "AncSecondaryStdInUwaPriL3") AncTypeSecondary.Standard.Inside.Uwa.Primary.L3 = num;
				if (name == "AncSecondaryStdInUwaPriLa") AncTypeSecondary.Standard.Inside.Uwa.Primary.La = num;
				if (name == "AncSecondaryStdInUwaPriNige") AncTypeSecondary.Standard.Inside.Uwa.Primary.Nige = num;
				if (name == "AncSecondaryStdInUwaPriNigeType") AncTypeSecondary.Standard.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryStdInUwaSecType") AncTypeSecondary.Standard.Inside.Uwa.Secondary.type = num;
				if (name == "AncSecondaryStdInUwaSecL1") AncTypeSecondary.Standard.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondaryStdInUwaSecL2") AncTypeSecondary.Standard.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondaryStdInUwaSecL3") AncTypeSecondary.Standard.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondaryStdInUwaSecLa") AncTypeSecondary.Standard.Inside.Uwa.Secondary.La = num;
				if (name == "AncSecondaryStdInUwaSecNige") AncTypeSecondary.Standard.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondaryStdInUwaSecNigeType") AncTypeSecondary.Standard.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryStdInShitaPriType") AncTypeSecondary.Standard.Inside.Shita.Primary.type = num;
				if (name == "AncSecondaryStdInShitaPriL1") AncTypeSecondary.Standard.Inside.Shita.Primary.L1 = num;
				if (name == "AncSecondaryStdInShitaPriL2") AncTypeSecondary.Standard.Inside.Shita.Primary.L2 = num;
				if (name == "AncSecondaryStdInShitaPriL3") AncTypeSecondary.Standard.Inside.Shita.Primary.L3 = num;
				if (name == "AncSecondaryStdInShitaPriLa") AncTypeSecondary.Standard.Inside.Shita.Primary.La = num;
				if (name == "AncSecondaryStdInShitaPriNige") AncTypeSecondary.Standard.Inside.Shita.Primary.Nige = num;
				if (name == "AncSecondaryStdInShitaPriNigeType") AncTypeSecondary.Standard.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryStdInShitaSecType") AncTypeSecondary.Standard.Inside.Shita.Secondary.type = num;
				if (name == "AncSecondaryStdInShitaSecL1") AncTypeSecondary.Standard.Inside.Shita.Secondary.L1 = num;
				if (name == "AncSecondaryStdInShitaSecL2") AncTypeSecondary.Standard.Inside.Shita.Secondary.L2 = num;
				if (name == "AncSecondaryStdInShitaSecL3") AncTypeSecondary.Standard.Inside.Shita.Secondary.L3 = num;
				if (name == "AncSecondaryStdInShitaSecLa") AncTypeSecondary.Standard.Inside.Shita.Secondary.La = num;
				if (name == "AncSecondaryStdInShitaSecNige") AncTypeSecondary.Standard.Inside.Shita.Secondary.Nige = num;
				if (name == "AncSecondaryStdInShitaSecNigeType") AncTypeSecondary.Standard.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				//最上階
				if (name == "AncSecondaryHiOutUwaPriType") AncTypeSecondary.Hight.Outside.Uwa.Primary.type = num;
				if (name == "AncSecondaryHiOutUwaPriL1") AncTypeSecondary.Hight.Outside.Uwa.Primary.L1 = num;
				if (name == "AncSecondaryHiOutUwaPriL2") AncTypeSecondary.Hight.Outside.Uwa.Primary.L2 = num;
				if (name == "AncSecondaryHiOutUwaPriL3") AncTypeSecondary.Hight.Outside.Uwa.Primary.L3 = num;
				if (name == "AncSecondaryHiOutUwaPriLa") AncTypeSecondary.Hight.Outside.Uwa.Primary.La = num;
				if (name == "AncSecondaryHiOutUwaPriNige") AncTypeSecondary.Hight.Outside.Uwa.Primary.Nige = num;
				if (name == "AncSecondaryHiOutUwaPriNigeType") AncTypeSecondary.Hight.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryHiOutUwaSecType") AncTypeSecondary.Hight.Outside.Uwa.Secondary.type = num;
				if (name == "AncSecondaryHiOutUwaSecL1") AncTypeSecondary.Hight.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondaryHiOutUwaSecL2") AncTypeSecondary.Hight.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondaryHiOutUwaSecL3") AncTypeSecondary.Hight.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondaryHiOutUwaSecLa") AncTypeSecondary.Hight.Outside.Uwa.Secondary.La = num;
				if (name == "AncSecondaryHiOutUwaSecNige") AncTypeSecondary.Hight.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondaryHiOutUwaSecNigeType") AncTypeSecondary.Hight.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryHiOutShitaPriType") AncTypeSecondary.Hight.Outside.Shita.Primary.type = num;
				if (name == "AncSecondaryHiOutShitaPriL1") AncTypeSecondary.Hight.Outside.Shita.Primary.L1 = num;
				if (name == "AncSecondaryHiOutShitaPriL2") AncTypeSecondary.Hight.Outside.Shita.Primary.L2 = num;
				if (name == "AncSecondaryHiOutShitaPriL3") AncTypeSecondary.Hight.Outside.Shita.Primary.L3 = num;
				if (name == "AncSecondaryHiOutShitaPriLa") AncTypeSecondary.Hight.Outside.Shita.Primary.La = num;
				if (name == "AncSecondaryHiOutShitaPriNige") AncTypeSecondary.Hight.Outside.Shita.Primary.Nige = num;
				if (name == "AncSecondaryHiOutShitaPriNigeType") AncTypeSecondary.Hight.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryHiOutShitaSecType") AncTypeSecondary.Hight.Outside.Shita.Secondary.type = num;
				if (name == "AncSecondaryHiOutShitaSecL1") AncTypeSecondary.Hight.Outside.Shita.Secondary.L1 = num;
				if (name == "AncSecondaryHiOutShitaSecL2") AncTypeSecondary.Hight.Outside.Shita.Secondary.L2 = num;
				if (name == "AncSecondaryHiOutShitaSecL3") AncTypeSecondary.Hight.Outside.Shita.Secondary.L3 = num;
				if (name == "AncSecondaryHiOutShitaSecLa") AncTypeSecondary.Hight.Outside.Shita.Secondary.La = num;
				if (name == "AncSecondaryHiOutShitaSecNige") AncTypeSecondary.Hight.Outside.Shita.Secondary.Nige = num;
				if (name == "AncSecondaryHiOutShitaSecNigeType") AncTypeSecondary.Hight.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryHiInUwaPriType") AncTypeSecondary.Hight.Inside.Uwa.Primary.type = num;
				if (name == "AncSecondaryHiInUwaPriL1") AncTypeSecondary.Hight.Inside.Uwa.Primary.L1 = num;
				if (name == "AncSecondaryHiInUwaPriL2") AncTypeSecondary.Hight.Inside.Uwa.Primary.L2 = num;
				if (name == "AncSecondaryHiInUwaPriL3") AncTypeSecondary.Hight.Inside.Uwa.Primary.L3 = num;
				if (name == "AncSecondaryHiInUwaPriLa") AncTypeSecondary.Hight.Inside.Uwa.Primary.La = num;
				if (name == "AncSecondaryHiInUwaPriNige") AncTypeSecondary.Hight.Inside.Uwa.Primary.Nige = num;
				if (name == "AncSecondaryHiInUwaPriNigeType") AncTypeSecondary.Hight.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryHiInUwaSecType") AncTypeSecondary.Hight.Inside.Uwa.Secondary.type = num;
				if (name == "AncSecondaryHiInUwaSecL1") AncTypeSecondary.Hight.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondaryHiInUwaSecL2") AncTypeSecondary.Hight.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondaryHiInUwaSecL3") AncTypeSecondary.Hight.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondaryHiInUwaSecLa") AncTypeSecondary.Hight.Inside.Uwa.Secondary.La = num;
				if (name == "AncSecondaryHiInUwaSecNige") AncTypeSecondary.Hight.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondaryHiInUwaSecNigeType") AncTypeSecondary.Hight.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryHiInShitaPriType") AncTypeSecondary.Hight.Inside.Shita.Primary.type = num;
				if (name == "AncSecondaryHiInShitaPriL1") AncTypeSecondary.Hight.Inside.Shita.Primary.L1 = num;
				if (name == "AncSecondaryHiInShitaPriL2") AncTypeSecondary.Hight.Inside.Shita.Primary.L2 = num;
				if (name == "AncSecondaryHiInShitaPriL3") AncTypeSecondary.Hight.Inside.Shita.Primary.L3 = num;
				if (name == "AncSecondaryHiInShitaPriLa") AncTypeSecondary.Hight.Inside.Shita.Primary.La = num;
				if (name == "AncSecondaryHiInShitaPriNige") AncTypeSecondary.Hight.Inside.Shita.Primary.Nige = num;
				if (name == "AncSecondaryHiInShitaPriNigeType") AncTypeSecondary.Hight.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryHiInShitaSecType") AncTypeSecondary.Hight.Inside.Shita.Secondary.type = num;
				if (name == "AncSecondaryHiInShitaSecL1") AncTypeSecondary.Hight.Inside.Shita.Secondary.L1 = num;
				if (name == "AncSecondaryHiInShitaSecL2") AncTypeSecondary.Hight.Inside.Shita.Secondary.L2 = num;
				if (name == "AncSecondaryHiInShitaSecL3") AncTypeSecondary.Hight.Inside.Shita.Secondary.L3 = num;
				if (name == "AncSecondaryHiInShitaSecLa") AncTypeSecondary.Hight.Inside.Shita.Secondary.La = num;
				if (name == "AncSecondaryHiInShitaSecNige") AncTypeSecondary.Hight.Inside.Shita.Secondary.Nige = num;
				if (name == "AncSecondaryHiInShitaSecNigeType") AncTypeSecondary.Hight.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				//基礎小梁
				if (name == "AncSecondaryKBaOutUwaPriType") AncTypeSecondary.KobariBase.Outside.Uwa.Primary.type = num;
				if (name == "AncSecondaryKBaOutUwaPriL1") AncTypeSecondary.KobariBase.Outside.Uwa.Primary.L1 = num;
				if (name == "AncSecondaryKBaOutUwaPriL2") AncTypeSecondary.KobariBase.Outside.Uwa.Primary.L2 = num;
				if (name == "AncSecondaryKBaOutUwaPriL3") AncTypeSecondary.KobariBase.Outside.Uwa.Primary.L3 = num;
				if (name == "AncSecondaryKBaOutUwaPriLa") AncTypeSecondary.KobariBase.Outside.Uwa.Primary.La = num;
				if (name == "AncSecondaryKBaOutUwaPriNige") AncTypeSecondary.KobariBase.Outside.Uwa.Primary.Nige = num;
				if (name == "AncSecondaryKBaOutUwaPriNigeType") AncTypeSecondary.KobariBase.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKBaOutUwaSecType") AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.type = num;
				if (name == "AncSecondaryKBaOutUwaSecL1") AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondaryKBaOutUwaSecL2") AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondaryKBaOutUwaSecL3") AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondaryKBaOutUwaSecLa") AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.La = num;
				if (name == "AncSecondaryKBaOutUwaSecNige") AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondaryKBaOutUwaSecNigeType") AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKBaOutShitaPriType") AncTypeSecondary.KobariBase.Outside.Shita.Primary.type = num;
				if (name == "AncSecondaryKBaOutShitaPriL1") AncTypeSecondary.KobariBase.Outside.Shita.Primary.L1 = num;
				if (name == "AncSecondaryKBaOutShitaPriL2") AncTypeSecondary.KobariBase.Outside.Shita.Primary.L2 = num;
				if (name == "AncSecondaryKBaOutShitaPriL3") AncTypeSecondary.KobariBase.Outside.Shita.Primary.L3 = num;
				if (name == "AncSecondaryKBaOutShitaPriLa") AncTypeSecondary.KobariBase.Outside.Shita.Primary.La = num;
				if (name == "AncSecondaryKBaOutShitaPriNige") AncTypeSecondary.KobariBase.Outside.Shita.Primary.Nige = num;
				if (name == "AncSecondaryKBaOutShitaPriNigeType") AncTypeSecondary.KobariBase.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKBaOutShitaSecType") AncTypeSecondary.KobariBase.Outside.Shita.Secondary.type = num;
				if (name == "AncSecondaryKBaOutShitaSecL1") AncTypeSecondary.KobariBase.Outside.Shita.Secondary.L1 = num;
				if (name == "AncSecondaryKBaOutShitaSecL2") AncTypeSecondary.KobariBase.Outside.Shita.Secondary.L2 = num;
				if (name == "AncSecondaryKBaOutShitaSecL3") AncTypeSecondary.KobariBase.Outside.Shita.Secondary.L3 = num;
				if (name == "AncSecondaryKBaOutShitaSecLa") AncTypeSecondary.KobariBase.Outside.Shita.Secondary.La = num;
				if (name == "AncSecondaryKBaOutShitaSecNige") AncTypeSecondary.KobariBase.Outside.Shita.Secondary.Nige = num;
				if (name == "AncSecondaryKBaOutShitaSecNigeType") AncTypeSecondary.KobariBase.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKBaInUwaPriType") AncTypeSecondary.KobariBase.Inside.Uwa.Primary.type = num;
				if (name == "AncSecondaryKBaInUwaPriL1") AncTypeSecondary.KobariBase.Inside.Uwa.Primary.L1 = num;
				if (name == "AncSecondaryKBaInUwaPriL2") AncTypeSecondary.KobariBase.Inside.Uwa.Primary.L2 = num;
				if (name == "AncSecondaryKBaInUwaPriL3") AncTypeSecondary.KobariBase.Inside.Uwa.Primary.L3 = num;
				if (name == "AncSecondaryKBaInUwaPriLa") AncTypeSecondary.KobariBase.Inside.Uwa.Primary.La = num;
				if (name == "AncSecondaryKBaInUwaPriNige") AncTypeSecondary.KobariBase.Inside.Uwa.Primary.Nige = num;
				if (name == "AncSecondaryKBaInUwaPriNigeType") AncTypeSecondary.KobariBase.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKBaInUwaSecType") AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.type = num;
				if (name == "AncSecondaryKBaInUwaSecL1") AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondaryKBaInUwaSecL2") AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondaryKBaInUwaSecL3") AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondaryKBaInUwaSecLa") AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.La = num;
				if (name == "AncSecondaryKBaInUwaSecNige") AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondaryKBaInUwaSecNigeType") AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKBaInShitaPriType") AncTypeSecondary.KobariBase.Inside.Shita.Primary.type = num;
				if (name == "AncSecondaryKBaInShitaPriL1") AncTypeSecondary.KobariBase.Inside.Shita.Primary.L1 = num;
				if (name == "AncSecondaryKBaInShitaPriL2") AncTypeSecondary.KobariBase.Inside.Shita.Primary.L2 = num;
				if (name == "AncSecondaryKBaInShitaPriL3") AncTypeSecondary.KobariBase.Inside.Shita.Primary.L3 = num;
				if (name == "AncSecondaryKBaInShitaPriLa") AncTypeSecondary.KobariBase.Inside.Shita.Primary.La = num;
				if (name == "AncSecondaryKBaInShitaPriNige") AncTypeSecondary.KobariBase.Inside.Shita.Primary.Nige = num;
				if (name == "AncSecondaryKBaInShitaPriNigeType") AncTypeSecondary.KobariBase.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKBaInShitaSecType") AncTypeSecondary.KobariBase.Inside.Shita.Secondary.type = num;
				if (name == "AncSecondaryKBaInShitaSecL1") AncTypeSecondary.KobariBase.Inside.Shita.Secondary.L1 = num;
				if (name == "AncSecondaryKBaInShitaSecL2") AncTypeSecondary.KobariBase.Inside.Shita.Secondary.L2 = num;
				if (name == "AncSecondaryKBaInShitaSecL3") AncTypeSecondary.KobariBase.Inside.Shita.Secondary.L3 = num;
				if (name == "AncSecondaryKBaInShitaSecLa") AncTypeSecondary.KobariBase.Inside.Shita.Secondary.La = num;
				if (name == "AncSecondaryKBaInShitaSecNige") AncTypeSecondary.KobariBase.Inside.Shita.Secondary.Nige = num;
				if (name == "AncSecondaryKBaInShitaSecNigeType") AncTypeSecondary.KobariBase.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				//一般階小梁
				if (name == "AncSecondaryKStdOutUwaPriType") AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.type = num;
				if (name == "AncSecondaryKStdOutUwaPriL1") AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.L1 = num;
				if (name == "AncSecondaryKStdOutUwaPriL2") AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.L2 = num;
				if (name == "AncSecondaryKStdOutUwaPriL3") AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.L3 = num;
				if (name == "AncSecondaryKStdOutUwaPriLa") AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.La = num;
				if (name == "AncSecondaryKStdOutUwaPriNige") AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.Nige = num;
				if (name == "AncSecondaryKStdOutUwaPriNigeType") AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKStdOutUwaSecType") AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.type = num;
				if (name == "AncSecondaryKStdOutUwaSecL1") AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondaryKStdOutUwaSecL2") AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondaryKStdOutUwaSecL3") AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondaryKStdOutUwaSecLa") AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.La = num;
				if (name == "AncSecondaryKStdOutUwaSecNige") AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondaryKStdOutUwaSecNigeType") AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKStdOutShitaPriType") AncTypeSecondary.KobariStandard.Outside.Shita.Primary.type = num;
				if (name == "AncSecondaryKStdOutShitaPriL1") AncTypeSecondary.KobariStandard.Outside.Shita.Primary.L1 = num;
				if (name == "AncSecondaryKStdOutShitaPriL2") AncTypeSecondary.KobariStandard.Outside.Shita.Primary.L2 = num;
				if (name == "AncSecondaryKStdOutShitaPriL3") AncTypeSecondary.KobariStandard.Outside.Shita.Primary.L3 = num;
				if (name == "AncSecondaryKStdOutShitaPriLa") AncTypeSecondary.KobariStandard.Outside.Shita.Primary.La = num;
				if (name == "AncSecondaryKStdOutShitaPriNige") AncTypeSecondary.KobariStandard.Outside.Shita.Primary.Nige = num;
				if (name == "AncSecondaryKStdOutShitaPriNigeType") AncTypeSecondary.KobariStandard.Outside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKStdOutShitaSecType") AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.type = num;
				if (name == "AncSecondaryKStdOutShitaSecL1") AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.L1 = num;
				if (name == "AncSecondaryKStdOutShitaSecL2") AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.L2 = num;
				if (name == "AncSecondaryKStdOutShitaSecL3") AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.L3 = num;
				if (name == "AncSecondaryKStdOutShitaSecLa") AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.La = num;
				if (name == "AncSecondaryKStdOutShitaSecNige") AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.Nige = num;
				if (name == "AncSecondaryKStdOutShitaSecNigeType") AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKStdInUwaPriType") AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.type = num;
				if (name == "AncSecondaryKStdInUwaPriL1") AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.L1 = num;
				if (name == "AncSecondaryKStdInUwaPriL2") AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.L2 = num;
				if (name == "AncSecondaryKStdInUwaPriL3") AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.L3 = num;
				if (name == "AncSecondaryKStdInUwaPriLa") AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.La = num;
				if (name == "AncSecondaryKStdInUwaPriNige") AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.Nige = num;
				if (name == "AncSecondaryKStdInUwaPriNigeType") AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKStdInUwaSecType") AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.type = num;
				if (name == "AncSecondaryKStdInUwaSecL1") AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.L1 = num;
				if (name == "AncSecondaryKStdInUwaSecL2") AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.L2 = num;
				if (name == "AncSecondaryKStdInUwaSecL3") AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.L3 = num;
				if (name == "AncSecondaryKStdInUwaSecLa") AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.La = num;
				if (name == "AncSecondaryKStdInUwaSecNige") AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.Nige = num;
				if (name == "AncSecondaryKStdInUwaSecNigeType") AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKStdInShitaPriType") AncTypeSecondary.KobariStandard.Inside.Shita.Primary.type = num;
				if (name == "AncSecondaryKStdInShitaPriL1") AncTypeSecondary.KobariStandard.Inside.Shita.Primary.L1 = num;
				if (name == "AncSecondaryKStdInShitaPriL2") AncTypeSecondary.KobariStandard.Inside.Shita.Primary.L2 = num;
				if (name == "AncSecondaryKStdInShitaPriL3") AncTypeSecondary.KobariStandard.Inside.Shita.Primary.L3 = num;
				if (name == "AncSecondaryKStdInShitaPriLa") AncTypeSecondary.KobariStandard.Inside.Shita.Primary.La = num;
				if (name == "AncSecondaryKStdInShitaPriNige") AncTypeSecondary.KobariStandard.Inside.Shita.Primary.Nige = num;
				if (name == "AncSecondaryKStdInShitaPriNigeType") AncTypeSecondary.KobariStandard.Inside.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "AncSecondaryKStdInShitaSecType") AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.type = num;
				if (name == "AncSecondaryKStdInShitaSecL1") AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.L1 = num;
				if (name == "AncSecondaryKStdInShitaSecL2") AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.L2 = num;
				if (name == "AncSecondaryKStdInShitaSecL3") AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.L3 = num;
				if (name == "AncSecondaryKStdInShitaSecLa") AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.La = num;
				if (name == "AncSecondaryKStdInShitaSecNige") AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.Nige = num;
				if (name == "AncSecondaryKStdInShitaSecNigeType") AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				#endregion

				#region 余長
				////////////////////////////////////////////////////////////////////////////////////////////////////////
				//余長タイプ
				//基礎大梁
				if (name == "YoBaOutUwaSidLPos") YotyouType.Base.Outside.Uwa.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoBaOutUwaSidLDPos") YotyouType.Base.Outside.Uwa.Side.dPosition = fnum;
				if (name == "YoBaOutUwaSidYotyou") YotyouType.Base.Outside.Uwa.Side.yotyou = num;
				if (name == "YoBaOutUwaCenLPos") YotyouType.Base.Outside.Uwa.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoBaOutUwaCenLDPos") YotyouType.Base.Outside.Uwa.Center.dPosition = fnum;
				if (name == "YoBaOutUwaCenYotyou") YotyouType.Base.Outside.Uwa.Center.yotyou = num;
				if (name == "YoBaOutShitaSidLPos") YotyouType.Base.Outside.Shita.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoBaOutShitaSidLDPos") YotyouType.Base.Outside.Shita.Side.dPosition = fnum;
				if (name == "YoBaOutShitaSidYotyou") YotyouType.Base.Outside.Shita.Side.yotyou = num;
				if (name == "YoBaOutShitaCenLPos") YotyouType.Base.Outside.Shita.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoBaOutShitaCenLDPos") YotyouType.Base.Outside.Shita.Center.dPosition = fnum;
				if (name == "YoBaOutShitaCenYotyou") YotyouType.Base.Outside.Shita.Center.yotyou = num;
				if (name == "YoBaInUwaSidLPos") YotyouType.Base.Inside.Uwa.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoBaInUwaSidLDPos") YotyouType.Base.Inside.Uwa.Side.dPosition = fnum;
				if (name == "YoBaInUwaSidYotyou") YotyouType.Base.Inside.Uwa.Side.yotyou = num;
				if (name == "YoBaInUwaCenLPos") YotyouType.Base.Inside.Uwa.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoBaInUwaCenLDPos") YotyouType.Base.Inside.Uwa.Center.dPosition = fnum;
				if (name == "YoBaInUwaCenYotyou") YotyouType.Base.Inside.Uwa.Center.yotyou = num;
				if (name == "YoBaInShitaSidLPos") YotyouType.Base.Inside.Shita.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoBaInShitaSidLDPos") YotyouType.Base.Inside.Shita.Side.dPosition = fnum;
				if (name == "YoBaInShitaSidYotyou") YotyouType.Base.Inside.Shita.Side.yotyou = num;
				if (name == "YoBaInShitaCenLPos") YotyouType.Base.Inside.Shita.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoBaInShitaCenLDPos") YotyouType.Base.Inside.Shita.Center.dPosition = fnum;
				if (name == "YoBaInShitaCenYotyou") YotyouType.Base.Inside.Shita.Center.yotyou = num;

				//一般階大梁
				if (name == "YoStdOutUwaSidLPos") YotyouType.Standard.Outside.Uwa.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoStdOutUwaSidLDPos") YotyouType.Standard.Outside.Uwa.Side.dPosition = fnum;
				if (name == "YoStdOutUwaSidYotyou") YotyouType.Standard.Outside.Uwa.Side.yotyou = num;
				if (name == "YoStdOutUwaCenLPos") YotyouType.Standard.Outside.Uwa.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoStdOutUwaCenLDPos") YotyouType.Standard.Outside.Uwa.Center.dPosition = fnum;
				if (name == "YoStdOutUwaCenYotyou") YotyouType.Standard.Outside.Uwa.Center.yotyou = num;
				if (name == "YoStdOutShitaSidLPos") YotyouType.Standard.Outside.Shita.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoStdOutShitaSidLDPos") YotyouType.Standard.Outside.Shita.Side.dPosition = fnum;
				if (name == "YoStdOutShitaSidYotyou") YotyouType.Standard.Outside.Shita.Side.yotyou = num;
				if (name == "YoStdOutShitaCenLPos") YotyouType.Standard.Outside.Shita.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoStdOutShitaCenLDPos") YotyouType.Standard.Outside.Shita.Center.dPosition = fnum;
				if (name == "YoStdOutShitaCenYotyou") YotyouType.Standard.Outside.Shita.Center.yotyou = num;
				if (name == "YoStdInUwaSidLPos") YotyouType.Standard.Inside.Uwa.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoStdInUwaSidLDPos") YotyouType.Standard.Inside.Uwa.Side.dPosition = fnum;
				if (name == "YoStdInUwaSidYotyou") YotyouType.Standard.Inside.Uwa.Side.yotyou = num;
				if (name == "YoStdInUwaCenLPos") YotyouType.Standard.Inside.Uwa.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoStdInUwaCenLDPos") YotyouType.Standard.Inside.Uwa.Center.dPosition = fnum;
				if (name == "YoStdInUwaCenYotyou") YotyouType.Standard.Inside.Uwa.Center.yotyou = num;
				if (name == "YoStdInShitaSidLPos") YotyouType.Standard.Inside.Shita.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoStdInShitaSidLDPos") YotyouType.Standard.Inside.Shita.Side.dPosition = fnum;
				if (name == "YoStdInShitaSidYotyou") YotyouType.Standard.Inside.Shita.Side.yotyou = num;
				if (name == "YoStdInShitaCenLPos") YotyouType.Standard.Inside.Shita.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoStdInShitaCenLDPos") YotyouType.Standard.Inside.Shita.Center.dPosition = fnum;
				if (name == "YoStdInShitaCenYotyou") YotyouType.Standard.Inside.Shita.Center.yotyou = num;

				//基礎小梁
				if (name == "YoKBaOutUwaSidLPos") YotyouType.KobariBase.Outside.Uwa.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKBaOutUwaSidLDPos") YotyouType.KobariBase.Outside.Uwa.Side.dPosition = fnum;
				if (name == "YoKBaOutUwaSidYotyou") YotyouType.KobariBase.Outside.Uwa.Side.yotyou = num;
				if (name == "YoKBaOutUwaCenLPos") YotyouType.KobariBase.Outside.Uwa.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKBaOutUwaCenLDPos") YotyouType.KobariBase.Outside.Uwa.Center.dPosition = fnum;
				if (name == "YoKBaOutUwaCenYotyou") YotyouType.KobariBase.Outside.Uwa.Center.yotyou = num;
				if (name == "YoKBaOutShitaSidLPos") YotyouType.KobariBase.Outside.Shita.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKBaOutShitaSidLDPos") YotyouType.KobariBase.Outside.Shita.Side.dPosition = fnum;
				if (name == "YoKBaOutShitaSidYotyou") YotyouType.KobariBase.Outside.Shita.Side.yotyou = num;
				if (name == "YoKBaOutShitaCenLPos") YotyouType.KobariBase.Outside.Shita.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKBaOutShitaCenLDPos") YotyouType.KobariBase.Outside.Shita.Center.dPosition = fnum;
				if (name == "YoKBaOutShitaCenYotyou") YotyouType.KobariBase.Outside.Shita.Center.yotyou = num;
				if (name == "YoKBaInUwaSidLPos") YotyouType.KobariBase.Inside.Uwa.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKBaInUwaSidLDPos") YotyouType.KobariBase.Inside.Uwa.Side.dPosition = fnum;
				if (name == "YoKBaInUwaSidYotyou") YotyouType.KobariBase.Inside.Uwa.Side.yotyou = num;
				if (name == "YoKBaInUwaCenLPos") YotyouType.KobariBase.Inside.Uwa.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKBaInUwaCenLDPos") YotyouType.KobariBase.Inside.Uwa.Center.dPosition = fnum;
				if (name == "YoKBaInUwaCenYotyou") YotyouType.KobariBase.Inside.Uwa.Center.yotyou = num;
				if (name == "YoKBaInShitaSidLPos") YotyouType.KobariBase.Inside.Shita.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKBaInShitaSidLDPos") YotyouType.KobariBase.Inside.Shita.Side.dPosition = fnum;
				if (name == "YoKBaInShitaSidYotyou") YotyouType.KobariBase.Inside.Shita.Side.yotyou = num;
				if (name == "YoKBaInShitaCenLPos") YotyouType.KobariBase.Inside.Shita.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKBaInShitaCenLDPos") YotyouType.KobariBase.Inside.Shita.Center.dPosition = fnum;
				if (name == "YoKBaInShitaCenYotyou") YotyouType.KobariBase.Inside.Shita.Center.yotyou = num;

				//一般階小梁
				if (name == "YoKStdOutUwaSidLPos") YotyouType.KobariStandard.Outside.Uwa.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKStdOutUwaSidLDPos") YotyouType.KobariStandard.Outside.Uwa.Side.dPosition = fnum;
				if (name == "YoKStdOutUwaSidYotyou") YotyouType.KobariStandard.Outside.Uwa.Side.yotyou = num;
				if (name == "YoKStdOutUwaCenLPos") YotyouType.KobariStandard.Outside.Uwa.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKStdOutUwaCenLDPos") YotyouType.KobariStandard.Outside.Uwa.Center.dPosition = fnum;
				if (name == "YoKStdOutUwaCenYotyou") YotyouType.KobariStandard.Outside.Uwa.Center.yotyou = num;
				if (name == "YoKStdOutShitaSidLPos") YotyouType.KobariStandard.Outside.Shita.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKStdOutShitaSidLDPos") YotyouType.KobariStandard.Outside.Shita.Side.dPosition = fnum;
				if (name == "YoKStdOutShitaSidYotyou") YotyouType.KobariStandard.Outside.Shita.Side.yotyou = num;
				if (name == "YoKStdOutShitaCenLPos") YotyouType.KobariStandard.Outside.Shita.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKStdOutShitaCenLDPos") YotyouType.KobariStandard.Outside.Shita.Center.dPosition = fnum;
				if (name == "YoKStdOutShitaCenYotyou") YotyouType.KobariStandard.Outside.Shita.Center.yotyou = num;
				if (name == "YoKStdInUwaSidLPos") YotyouType.KobariStandard.Inside.Uwa.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKStdInUwaSidLDPos") YotyouType.KobariStandard.Inside.Uwa.Side.dPosition = fnum;
				if (name == "YoKStdInUwaSidYotyou") YotyouType.KobariStandard.Inside.Uwa.Side.yotyou = num;
				if (name == "YoKStdInUwaCenLPos") YotyouType.KobariStandard.Inside.Uwa.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKStdInUwaCenLDPos") YotyouType.KobariStandard.Inside.Uwa.Center.dPosition = fnum;
				if (name == "YoKStdInUwaCenYotyou") YotyouType.KobariStandard.Inside.Uwa.Center.yotyou = num;
				if (name == "YoKStdInShitaSidLPos") YotyouType.KobariStandard.Inside.Shita.Side.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKStdInShitaSidLDPos") YotyouType.KobariStandard.Inside.Shita.Side.dPosition = fnum;
				if (name == "YoKStdInShitaSidYotyou") YotyouType.KobariStandard.Inside.Shita.Side.yotyou = num;
				if (name == "YoKStdInShitaCenLPos") YotyouType.KobariStandard.Inside.Shita.Center.Lo_pos = (GirderPosTypes)num;
				if (name == "YoKStdInShitaCenLDPos") YotyouType.KobariStandard.Inside.Shita.Center.dPosition = fnum;
				if (name == "YoKStdInShitaCenYotyou") YotyouType.KobariStandard.Inside.Shita.Center.yotyou = num;

				#endregion


				#region 余長のタイプ
				if (name == "LoNormalGirder") LoNormalGirder = num;
				if (name == "LoNormalBeam") LoNormalBeam = num;
				if (name == "LoFoundationGirder") LoFoundationGirder = num;
				if (name == "LoFoundationBeam") LoFoundationBeam = num;


				#endregion

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				// ハンチ
				if (name == "HanchiTeityakuToIn") HanchiTeityaku.toIn = num;
				if (name == "HanchiTeityakuToOut") HanchiTeityaku.toOut = num;

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				//キャンティの定着・余長

				#region Primary

				if (name == "CantyTeiStdUwaPriType") Canty.Teityaku.Standard.Uwa.Primary.type = num;
				if (name == "CantyTeiStdUwaPriL1") Canty.Teityaku.Standard.Uwa.Primary.L1 = num;
				if (name == "CantyTeiStdUwaPriL2") Canty.Teityaku.Standard.Uwa.Primary.L2 = num;
				if (name == "CantyTeiStdUwaPriL3") Canty.Teityaku.Standard.Uwa.Primary.L3 = num;
				if (name == "CantyTeiStdUwaPriLa") Canty.Teityaku.Standard.Uwa.Primary.La = num;
				if (name == "CantyTeiStdUwaPriNige") Canty.Teityaku.Standard.Uwa.Primary.Nige = num;
				if (name == "CantyTeiStdUwaPriNigeType") Canty.Teityaku.Standard.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantyTeiStdUwaSecType") Canty.Teityaku.Standard.Uwa.Secondary.type = num;
				if (name == "CantyTeiStdUwaSecL1") Canty.Teityaku.Standard.Uwa.Secondary.L1 = num;
				if (name == "CantyTeiStdUwaSecL2") Canty.Teityaku.Standard.Uwa.Secondary.L2 = num;
				if (name == "CantyTeiStdUwaSecL3") Canty.Teityaku.Standard.Uwa.Secondary.L3 = num;
				if (name == "CantyTeiStdUwaSecLa") Canty.Teityaku.Standard.Uwa.Secondary.La = num;
				if (name == "CantyTeiStdUwaSecNige") Canty.Teityaku.Standard.Uwa.Secondary.Nige = num;
				if (name == "CantyTeiStdUwaSecNigeType") Canty.Teityaku.Standard.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantyTeiStdShitaPriType") Canty.Teityaku.Standard.Shita.Primary.type = num;
				if (name == "CantyTeiStdShitaPriL1") Canty.Teityaku.Standard.Shita.Primary.L1 = num;
				if (name == "CantyTeiStdShitaPriL2") Canty.Teityaku.Standard.Shita.Primary.L2 = num;
				if (name == "CantyTeiStdShitaPriL3") Canty.Teityaku.Standard.Shita.Primary.L3 = num;
				if (name == "CantyTeiStdShitaPriLa") Canty.Teityaku.Standard.Shita.Primary.La = num;
				if (name == "CantyTeiStdShitaPriNige") Canty.Teityaku.Standard.Shita.Primary.Nige = num;
				if (name == "CantyTeiStdShitaPriNigeType") Canty.Teityaku.Standard.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantyTeiStdShitaSecType") Canty.Teityaku.Standard.Shita.Secondary.type = num;
				if (name == "CantyTeiStdShitaSecL1") Canty.Teityaku.Standard.Shita.Secondary.L1 = num;
				if (name == "CantyTeiStdShitaSecL2") Canty.Teityaku.Standard.Shita.Secondary.L2 = num;
				if (name == "CantyTeiStdShitaSecL3") Canty.Teityaku.Standard.Shita.Secondary.L3 = num;
				if (name == "CantyTeiStdShitaSecLa") Canty.Teityaku.Standard.Shita.Secondary.La = num;
				if (name == "CantyTeiStdShitaSecNige") Canty.Teityaku.Standard.Shita.Secondary.Nige = num;
				if (name == "CantyTeiStdShitaSecNigeType") Canty.Teityaku.Standard.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				if (name == "CantyTeiBaUwaPriType") Canty.Teityaku.Base.Uwa.Primary.type = num;
				if (name == "CantyTeiBaUwaPriL1") Canty.Teityaku.Base.Uwa.Primary.L1 = num;
				if (name == "CantyTeiBaUwaPriL2") Canty.Teityaku.Base.Uwa.Primary.L2 = num;
				if (name == "CantyTeiBaUwaPriL3") Canty.Teityaku.Base.Uwa.Primary.L3 = num;
				if (name == "CantyTeiBaUwaPriLa") Canty.Teityaku.Base.Uwa.Primary.La = num;
				if (name == "CantyTeiBaUwaPriNige") Canty.Teityaku.Base.Uwa.Primary.Nige = num;
				if (name == "CantyTeiBaUwaPriNigeType") Canty.Teityaku.Base.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantyTeiBaUwaSecType") Canty.Teityaku.Base.Uwa.Secondary.type = num;
				if (name == "CantyTeiBaUwaSecL1") Canty.Teityaku.Base.Uwa.Secondary.L1 = num;
				if (name == "CantyTeiBaUwaSecL2") Canty.Teityaku.Base.Uwa.Secondary.L2 = num;
				if (name == "CantyTeiBaUwaSecL3") Canty.Teityaku.Base.Uwa.Secondary.L3 = num;
				if (name == "CantyTeiBaUwaSecLa") Canty.Teityaku.Base.Uwa.Secondary.La = num;
				if (name == "CantyTeiBaUwaSecNige") Canty.Teityaku.Base.Uwa.Secondary.Nige = num;
				if (name == "CantyTeiBaUwaSecNigeType") Canty.Teityaku.Base.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantyTeiBaShitaPriType") Canty.Teityaku.Base.Shita.Primary.type = num;
				if (name == "CantyTeiBaShitaPriL1") Canty.Teityaku.Base.Shita.Primary.L1 = num;
				if (name == "CantyTeiBaShitaPriL2") Canty.Teityaku.Base.Shita.Primary.L2 = num;
				if (name == "CantyTeiBaShitaPriL3") Canty.Teityaku.Base.Shita.Primary.L3 = num;
				if (name == "CantyTeiBaShitaPriLa") Canty.Teityaku.Base.Shita.Primary.La = num;
				if (name == "CantyTeiBaShitaPriNige") Canty.Teityaku.Base.Shita.Primary.Nige = num;
				if (name == "CantyTeiBaShitaPriNigeType") Canty.Teityaku.Base.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantyTeiBaShitaSecType") Canty.Teityaku.Base.Shita.Secondary.type = num;
				if (name == "CantyTeiBaShitaSecL1") Canty.Teityaku.Base.Shita.Secondary.L1 = num;
				if (name == "CantyTeiBaShitaSecL2") Canty.Teityaku.Base.Shita.Secondary.L2 = num;
				if (name == "CantyTeiBaShitaSecL3") Canty.Teityaku.Base.Shita.Secondary.L3 = num;
				if (name == "CantyTeiBaShitaSecLa") Canty.Teityaku.Base.Shita.Secondary.La = num;
				if (name == "CantyTeiBaShitaSecNige") Canty.Teityaku.Base.Shita.Secondary.Nige = num;
				if (name == "CantyTeiBaShitaSecNigeType") Canty.Teityaku.Base.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				#endregion

				#region Secondary

				if (name == "CantiTeiSecondaryStdUwaPriType") Canty.TeityakuSecondary.Standard.Uwa.Primary.type = num;
				if (name == "CantiTeiSecondaryStdUwaPriL1") Canty.TeityakuSecondary.Standard.Uwa.Primary.L1 = num;
				if (name == "CantiTeiSecondaryStdUwaPriL2") Canty.TeityakuSecondary.Standard.Uwa.Primary.L2 = num;
				if (name == "CantiTeiSecondaryStdUwaPriL3") Canty.TeityakuSecondary.Standard.Uwa.Primary.L3 = num;
				if (name == "CantiTeiSecondaryStdUwaPriLa") Canty.TeityakuSecondary.Standard.Uwa.Primary.La = num;
				if (name == "CantiTeiSecondaryStdUwaPriNige") Canty.TeityakuSecondary.Standard.Uwa.Primary.Nige = num;
				if (name == "CantiTeiSecondaryStdUwaPriNigeType") Canty.TeityakuSecondary.Standard.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantiTeiSecondaryStdUwaSecType") Canty.TeityakuSecondary.Standard.Uwa.Secondary.type = num;
				if (name == "CantiTeiSecondaryStdUwaSecL1") Canty.TeityakuSecondary.Standard.Uwa.Secondary.L1 = num;
				if (name == "CantiTeiSecondaryStdUwaSecL2") Canty.TeityakuSecondary.Standard.Uwa.Secondary.L2 = num;
				if (name == "CantiTeiSecondaryStdUwaSecL3") Canty.TeityakuSecondary.Standard.Uwa.Secondary.L3 = num;
				if (name == "CantiTeiSecondaryStdUwaSecLa") Canty.TeityakuSecondary.Standard.Uwa.Secondary.La = num;
				if (name == "CantiTeiSecondaryStdUwaSecNige") Canty.TeityakuSecondary.Standard.Uwa.Secondary.Nige = num;
				if (name == "CantiTeiSecondaryStdUwaSecNigeType") Canty.TeityakuSecondary.Standard.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantiTeiSecondaryStdShitaPriType") Canty.TeityakuSecondary.Standard.Shita.Primary.type = num;
				if (name == "CantiTeiSecondaryStdShitaPriL1") Canty.TeityakuSecondary.Standard.Shita.Primary.L1 = num;
				if (name == "CantiTeiSecondaryStdShitaPriL2") Canty.TeityakuSecondary.Standard.Shita.Primary.L2 = num;
				if (name == "CantiTeiSecondaryStdShitaPriL3") Canty.TeityakuSecondary.Standard.Shita.Primary.L3 = num;
				if (name == "CantiTeiSecondaryStdShitaPriLa") Canty.TeityakuSecondary.Standard.Shita.Primary.La = num;
				if (name == "CantiTeiSecondaryStdShitaPriNige") Canty.TeityakuSecondary.Standard.Shita.Primary.Nige = num;
				if (name == "CantiTeiSecondaryStdShitaPriNigeType") Canty.TeityakuSecondary.Standard.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantiTeiSecondaryStdShitaSecType") Canty.TeityakuSecondary.Standard.Shita.Secondary.type = num;
				if (name == "CantiTeiSecondaryStdShitaSecL1") Canty.TeityakuSecondary.Standard.Shita.Secondary.L1 = num;
				if (name == "CantiTeiSecondaryStdShitaSecL2") Canty.TeityakuSecondary.Standard.Shita.Secondary.L2 = num;
				if (name == "CantiTeiSecondaryStdShitaSecL3") Canty.TeityakuSecondary.Standard.Shita.Secondary.L3 = num;
				if (name == "CantiTeiSecondaryStdShitaSecLa") Canty.TeityakuSecondary.Standard.Shita.Secondary.La = num;
				if (name == "CantiTeiSecondaryStdShitaSecNige") Canty.TeityakuSecondary.Standard.Shita.Secondary.Nige = num;
				if (name == "CantiTeiSecondaryStdShitaSecNigeType") Canty.TeityakuSecondary.Standard.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				if (name == "CantiTeiSecondaryBaUwaPriType") Canty.TeityakuSecondary.Base.Uwa.Primary.type = num;
				if (name == "CantiTeiSecondaryBaUwaPriL1") Canty.TeityakuSecondary.Base.Uwa.Primary.L1 = num;
				if (name == "CantiTeiSecondaryBaUwaPriL2") Canty.TeityakuSecondary.Base.Uwa.Primary.L2 = num;
				if (name == "CantiTeiSecondaryBaUwaPriL3") Canty.TeityakuSecondary.Base.Uwa.Primary.L3 = num;
				if (name == "CantiTeiSecondaryBaUwaPriLa") Canty.TeityakuSecondary.Base.Uwa.Primary.La = num;
				if (name == "CantiTeiSecondaryBaUwaPriNige") Canty.TeityakuSecondary.Base.Uwa.Primary.Nige = num;
				if (name == "CantiTeiSecondaryBaUwaPriNigeType") Canty.TeityakuSecondary.Base.Uwa.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantiTeiSecondaryBaUwaSecType") Canty.TeityakuSecondary.Base.Uwa.Secondary.type = num;
				if (name == "CantiTeiSecondaryBaUwaSecL1") Canty.TeityakuSecondary.Base.Uwa.Secondary.L1 = num;
				if (name == "CantiTeiSecondaryBaUwaSecL2") Canty.TeityakuSecondary.Base.Uwa.Secondary.L2 = num;
				if (name == "CantiTeiSecondaryBaUwaSecL3") Canty.TeityakuSecondary.Base.Uwa.Secondary.L3 = num;
				if (name == "CantiTeiSecondaryBaUwaSecLa") Canty.TeityakuSecondary.Base.Uwa.Secondary.La = num;
				if (name == "CantiTeiSecondaryBaUwaSecNige") Canty.TeityakuSecondary.Base.Uwa.Secondary.Nige = num;
				if (name == "CantiTeiSecondaryBaUwaSecNigeType") Canty.TeityakuSecondary.Base.Uwa.Secondary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantiTeiSecondaryBaShitaPriType") Canty.TeityakuSecondary.Base.Shita.Primary.type = num;
				if (name == "CantiTeiSecondaryBaShitaPriL1") Canty.TeityakuSecondary.Base.Shita.Primary.L1 = num;
				if (name == "CantiTeiSecondaryBaShitaPriL2") Canty.TeityakuSecondary.Base.Shita.Primary.L2 = num;
				if (name == "CantiTeiSecondaryBaShitaPriL3") Canty.TeityakuSecondary.Base.Shita.Primary.L3 = num;
				if (name == "CantiTeiSecondaryBaShitaPriLa") Canty.TeityakuSecondary.Base.Shita.Primary.La = num;
				if (name == "CantiTeiSecondaryBaShitaPriNige") Canty.TeityakuSecondary.Base.Shita.Primary.Nige = num;
				if (name == "CantiTeiSecondaryBaShitaPriNigeType") Canty.TeityakuSecondary.Base.Shita.Primary.NigeType = (TeityakuNigeTypes)num;
				if (name == "CantiTeiSecondaryBaShitaSecType") Canty.TeityakuSecondary.Base.Shita.Secondary.type = num;
				if (name == "CantiTeiSecondaryBaShitaSecL1") Canty.TeityakuSecondary.Base.Shita.Secondary.L1 = num;
				if (name == "CantiTeiSecondaryBaShitaSecL2") Canty.TeityakuSecondary.Base.Shita.Secondary.L2 = num;
				if (name == "CantiTeiSecondaryBaShitaSecL3") Canty.TeityakuSecondary.Base.Shita.Secondary.L3 = num;
				if (name == "CantiTeiSecondaryBaShitaSecLa") Canty.TeityakuSecondary.Base.Shita.Secondary.La = num;
				if (name == "CantiTeiSecondaryBaShitaSecNige") Canty.TeityakuSecondary.Base.Shita.Secondary.Nige = num;
				if (name == "CantiTeiSecondaryBaShitaSecNigeType") Canty.TeityakuSecondary.Base.Shita.Secondary.NigeType = (TeityakuNigeTypes)num;

				#endregion

				if (name == "CantyYotyouLPos") Canty.Yotyou.Lo_pos = (CantyPosTypes)num;
				if (name == "CantyYotyouYotyou") Canty.Yotyou.yotyou = num;
				if (name == "CantySentanNige") Canty.Sentan.Nige = num;

				//直定着の許可
				if (name == "DirectStrateAnc") StrateType.Anc = num != 0;
				if (name == "DirectStrateYotyouFromPil") StrateType.YotyouFromPil = num != 0;

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				// 腹筋の定着・余長
				if (name == "HaraTeityakuBaseL1") Hara.Teityaku.Base.L1 = num;
				if (name == "HaraTeityakuBaseLength") Hara.Teityaku.Base.Lenght = num;
				if (name == "HaraYotyouBaseType") Hara.Yotyou.Base.type = num; //腹筋余長
				if (name == "HaraYotyouBaseYotyou") Hara.Yotyou.Base.yotyou = num; //腹筋余長
				if (name == "HaraTeityakuStandardL1") Hara.Teityaku.Standard.L1 = num;
				if (name == "HaraTeityakuStandardLength") Hara.Teityaku.Standard.Lenght = num;
				if (name == "HaraYotyouStandardType") Hara.Yotyou.Standard.type = num; //腹筋余長
				if (name == "HaraYotyouStandardYotyou") Hara.Yotyou.Standard.yotyou = num; //腹筋余長
				if (name == "HaraJointMode") Joint.Position.HaraMode = (HaraModes)num; //継手のモード

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				// キャンティの先端タイプ
				if (name == "CantiTipTypeNormalUpType") Canty.CantiTipsTypeNormal.Up.Type = (CantiTipTypes)num;
				if (name == "CantiTipTypeNormalUpShortLap") Canty.CantiTipsTypeNormal.Up.ShortLapLength = num;
				if (name == "CantiTipTypeNormalDownType") Canty.CantiTipsTypeNormal.Down.Type = (CantiTipTypes)num;
				if (name == "CantiTipTypeNormalDownShortLap") Canty.CantiTipsTypeNormal.Down.ShortLapLength = num;
				if (name == "CantiTipTypeFoundationUpType") Canty.CantiTipsTypeFoundation.Up.Type = (CantiTipTypes)num;
				if (name == "CantiTipTypeFoundationUpShortLap") Canty.CantiTipsTypeFoundation.Up.ShortLapLength = num;
				if (name == "CantiTipTypeFoundationDownType") Canty.CantiTipsTypeFoundation.Down.Type = (CantiTipTypes)num;
				if (name == "CantiTipTypeFoundationDownShortLap") Canty.CantiTipsTypeFoundation.Down.ShortLapLength = num;

				if (name == "CantiTipKaburiNige") Canty.CantiTipKaburiNige = num;
				if (name == "CantyHaraTipType") Canty.HaraTipType = (CantiHaraTipType)num;


				////////////////////////////////////////////////////////////////////////////////////////////////////////
				// リストのサイドタイプ適用ルール
				if (name == "NearSideIsCantyRule") ListSideTypeRule.NearSideCanty = num != 0;


				////////////////////////////////////////////////////////////////////////////////////////////////////////
				//スターラップ 分割
				if (name == "StarlapMeshuJointLen") Stirrup.Utitugi.JointLength = num; //旧
				if (name == "StarlapMeshuTaiatsu") Stirrup.Utitugi.Taiatsu = num; //旧

				if (name == "StirrupUtitugiJointLen") Stirrup.Utitugi.JointLength = num;
				if (name == "StirrupUtitugiTaiatsu") Stirrup.Utitugi.Taiatsu = num;
				if (name == "StirrupUtitugiDansu") Stirrup.Utitugi.Dansu = num;
				if (name == "StirrupUtitugdistance") Stirrup.Utitugi.Distance = num;
				if (name == "StirrupUtitugiPositionH") Stirrup.Utitugi.PositionH[co] = num;


				////////////////////////////////////////////////////////////////////////////////////////////////////////
				//スターラップのデフォルト形状
				if (name == "StirrupStirrup") Stirrup.stirrup = num;
				if (name == "StirrupCaptay") Stirrup.captay = num;
				if (name == "StirrupNakagoType2") Stirrup.Nakago.type2 = num;
				if (name == "StirrupNakagoType3") Stirrup.Nakago.type3 = num;
				if (name == "StirrupNakagoType4") Stirrup.Nakago.type4 = num;
				if (name == "StirrupHabadomeType2") Stirrup.Habadome.type2 = num;
				if (name == "StirrupHabadomeType3") Stirrup.Habadome.type3 = num;
				if (name == "StirrupHabadomeType4") Stirrup.Habadome.type4 = num;

				if (name == "StirrupMeshCapEnable") Stirrup.MeshCap.Enable = num != 0;
				if (name == "StirrupMeshCapYotyou") Stirrup.MeshCap.Yotyou = num;

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				//段差・芯ずれ
				if (name == "DansaBase") Dansa.Base = fnum;
				if (name == "DansaStandard") Dansa.standard = fnum;
				if (name == "ShinzureBase") Shinzure.Base = fnum;
				if (name == "ShinzureStandard") Shinzure.standard = fnum;

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				//まるめ長さ
				if (name == "MarumeTeishakuDivide") MarumeLen.TeishakuDivide = num;
				if (name == "MarumeTieshakuLow") MarumeLen.TeishakuLow = num;
				if (name == "MarumeTieshakuUp") MarumeLen.TeishakuUp = num;
				if (name == "MarumeAnc") MarumeLen.Anc = num;
				if (name == "MarumeHatarakiDispMode") MarumeLen.HatarakiDispMode = num != 0;
				if (name == "MaruleTopYotyouTeishaku") MarumeLen.YotyouTeishaku = num;
				if (name == "MarumeEndRodMarume") MarumeLen.EndRodMarume = num;
				if (name == "MarumeConstMargin") MarumeLen.ConstMargin = num;

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				//鉄筋種別名称
				if (name == "RodStrongKindNameEnable") EnableRodStrongKindName = num;
				if (name == "RodStrongKindNameMode") RodStrongKindNameMode = (RodStrongKindNameModes)num;
				if (name == "RorStrongKindNameD") RodStrongKindName.D = str;
				if (name == "RorStrongKindNameS") RodStrongKindName.S = str;
				if (name == "RorStrongKindNameH") RodStrongKindName.H = str;
				if (name == "RorStrongKindNameU") RodStrongKindName.U = str;
				if (name == "RodKind") RodKind = (RodKinds)num;
				if (name == "RodDm") Dm = num;
				if (name == "RodStrongKindNameExtraName")
				{
					var item = RodStrongKindNameExtra.Data.Find(st => st.Dm == Dm && st.RodKind == RodKind);
					if (item != null)
					{
						item.Name = str;
					}
				}
				////////////////////////////////////////////////////////////////////////////////////////////////////////
				//段取り筋
				if (name == "DandoriEnable") Dandori.Dandori_Data[co].Enable = num != 0;
				if (name == "DandoriStrong") Dandori.Dandori_Data[co].Strong = num;
				if (name == "DandoriDm") Dandori.Dandori_Data[co].Dm = num;
				if (name == "DandoriLengthDivide") Dandori.Dandori_Data[co].LengthDivide = num;
				if (name == "DandoriLowNum") Dandori.Dandori_Data[co].LowNum = num;
				if (name == "DandoriHiNum") Dandori.Dandori_Data[co].HiNum = num;
				if (name == "DandoriTeityaku") Dandori.Dandori_Data[co].Teityaku = num;
				if (name == "DandoriLapLen") Dandori.Dandori_Data[co].LapLen = num;

				if (name == "SlabOsaeEnable") Dandori.SlabOsae_Data[co].Enable = num != 0;
				if (name == "SlabOsaeStrong") Dandori.SlabOsae_Data[co].Strong = num;
				if (name == "SlabOsaeDm") Dandori.SlabOsae_Data[co].Dm = num;
				if (name == "SlabOsaeLengthDivide") Dandori.SlabOsae_Data[co].LengthDivide = num;
				if (name == "SlabOsaeLowNum") Dandori.SlabOsae_Data[co].LowNum = num;
				if (name == "SlabOsaeHiNum") Dandori.SlabOsae_Data[co].HiNum = num;
				if (name == "SlabOsaeTeityaku") Dandori.SlabOsae_Data[co].Teityaku = num;
				if (name == "SlabOsaeLapLen") Dandori.SlabOsae_Data[co].LapLen = num;


				if (name == "DandoriMarumeLenDivide") Dandori.Marume.LengthDivide = num;
				if (name == "DandoriMarumeLowLen") Dandori.Marume.LowLen = num;
				if (name == "DandoriMarumeHiLen") Dandori.Marume.HiLen = num;
				if (name == "DandoriLimitLen") Dandori.LimitLength = num;
				/*
				if (name == "DandoriTsuriageVerticalEnable") Dandori.TsuriageVertical.Enable = num != 0;
				if (name == "DandoriTsuriageVerticalStrong") Dandori.TsuriageVertical.Strong = num;
				if (name == "DandoriTsuriageVerticalDm") Dandori.TsuriageVertical.Dm = num;
				if (name == "DandoriTsuriageVerticalPitch") Dandori.TsuriageVertical.Pitch = num;
				*/

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				//カプラテーブル
				if (name == "AkTableEnable") AkTableEnable = num != 0 ? true : false;
				if (name == "bDaboTableWorning") bDaboTableWorning = num != 0;
				if (name == "bDabuHoujun") bDabuHyoujun = num != 0;

				if (name == "coupler") coupler = num;
				if (name == "strong") strong = num;
				if (name == "str") stir = num;
				if (name == "main") main = num;
				if (name == "YoCouplerDaboIndex") CouplerType[coupler].DaboType[strong].DataIndex[stir, main] = num;
				if (name == "MachineJointCouplerType") MachineJointCouplerType = (CouplerType)num;

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				//フカシ
				if (name == "FukashiTeityakuL1") Fukashi.Teityaku.L1 = num;
				if (name == "FukashiTeityakuL2") Fukashi.Teityaku.L2 = num;
				if (name == "FukashiTeityakuL3") Fukashi.Teityaku.L3 = num;
				if (name == "FukashiTeityakuL4") Fukashi.Teityaku.L4 = num;
				if (name == "FukashiTeityakuNige") Fukashi.Teityaku.Nige = num;
				if (name == "FukashiJointTypeShukin") Fukashi.Joint.ShukinJointType = num;
				if (name == "FukashiJointTypeHara") Fukashi.Joint.HaraJointType = num;
				if (name == "FukashiJointMaxLen") Fukashi.Joint.JointMaxLen = num;

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				// PC
				if (name == "PC_DefaultBodyType") CPCSpec.DefaultBodyType = (BlockPCTypes)num;
				if (name == "PC_DefaultSpanPCType") CPCSpec.SpanPCType = (SpanPCTypes)num;
				if (name == "PC_DefaultEndPilJoint") CPCSpec.EndPilJoint = (EndPilJoints)num;

				if (name == "PC_SidePos_Type") CPCSpec.CSidePosition.PosType = (PCJoint.PosTypes)num;
				if (name == "PC_SidePos_Position") CPCSpec.CSidePosition.position = num;
				if (name == "PC_CenterPos_Type") CPCSpec.CCenterPosition.AlignType = (PCJointCenter.AlignTypes)num;
				if (name == "PC_CenterPos_JointType") CPCSpec.CCenterPosition.CPCJoint.PosType = (PCJoint.PosTypes)num;
				if (name == "PC_CenterPos_JointPos") CPCSpec.CCenterPosition.CPCJoint.position = num;

				////////////////////////////////////////////////////////////////////////////////////////////////////////
				// ネジ在来
				if (name == "NejiZairaiData")
				{
					var arr=str.Split('_');
					if (arr.Length == 3)
					{
						var nums = new int[3];
						for (var i = 0; i < 3; i++)
						{
							nums[i] = Convert.ToInt32(arr[i]);
						}

						var stro = (RodKinds)nums[0];
						var dm = nums[1];
						var neji = (NejiZairais)nums[2];

						var data = CNejiZairai.Datas.Find(d => d.Dm == dm && d.Strong == stro);
						if (data != null)
						{
							data.NejiZairai = neji;
						}
					}
				}

			}

			DR.Close();
			#endregion

			#region チェック

			if (MarumeLen.Anc <= 0) MarumeLen.Anc = 10;
			if (MarumeLen.TeishakuLow <= 0) MarumeLen.TeishakuLow = 10;
			if (MarumeLen.TeishakuUp <= 0) MarumeLen.TeishakuUp = 10;
			if (Dandori.Marume.HiLen <= 0) Dandori.Marume.HiLen = 10;
			if (Dandori.Marume.LowLen <= 0) Dandori.Marume.LowLen = 10;
			if (Dandori.LimitLength < 1000) Dandori.LimitLength = 1000;
			for (int i = 0; i < 4; i++)
			{
				int laplen = Dandori.Dandori_Data[i].Dm * Dandori.Dandori_Data[i].LapLen;
				if (Dandori.LimitLength < laplen)
				{
					Dandori.LimitLength = laplen + 100;

					string str2 = "段取り筋のラップ長さが限界寸法を超えています。\n\n";
					str2 += "強制的に限界寸法を引き上げました。\n";
					str2 += "段取り筋の仕様部分の見直しを行ってください。";
					MessageBox.Show(str2, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
				}
			}
			
			if (ReleaseNo < 6)
			{
				Canty.CantiTipsTypeNormal.Up.Type = CantiTipTypes.Anchor;
				Canty.CantiTipsTypeNormal.Down.Type = CantiTipTypes.Anchor;
				Canty.CantiTipsTypeFoundation.Up.Type = CantiTipTypes.Anchor;
				Canty.CantiTipsTypeFoundation.Down.Type = CantiTipTypes.Anchor;
			}

			#endregion

			return true;
		}

		public bool WriteSpec(string Filename)
		{
			const int RODMAX = 12;
			DataWrite DW = new DataWrite();
			if (DW.Open(Filename) == false)
			{
				return false;
			}

			//-----------------------------------------------------------------------------------------------------------------
			DW.dString(":: GirSpec Format Version 1.01 ::"); DW.dEnter();
			DW.dString("----------------------------------------------"); DW.dEnter();
			DW.dWrite("ReleaseNo",6,10); DW.dEnter();
			DW.dString("----------------------------------------------"); DW.dEnter();
			DW.dWrite("KaburiMode",Kaburi.Mode,5); DW.dEnter();
			DW.dString("----------------------------------------------"); DW.dEnter();
			DW.dWrite("KaburiSekisan",Kaburi.Sekisan,5); DW.dEnter();
			DW.dString("----------------------------------------------"); DW.dEnter();
			for(int i=0;i<6;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("KaburiSekohGirWid",Kaburi.Sekoh.GirWid[i],5);
				DW.dEnter();
			}
			for(int i=0;i<2;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("KaburiSekohGirHight", Kaburi.Sekoh.GirHight[i].Value, 5);
				DW.dWrite("KaburiSekohGirHightLow", Kaburi.Sekoh.GirHight[i].Low, 5);
				DW.dEnter();
			}
			DW.dWrite("count",0,3);
			DW.dWrite("KaburiSekohBeamWid",Kaburi.Sekoh.BeamWid,5);
			DW.dEnter();
			for(int i=0;i<2;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("KaburiSekohBeamHight", Kaburi.Sekoh.BeamHight[i].Value, 5);
				DW.dWrite("KaburiSekohBeamHightLow", Kaburi.Sekoh.BeamHight[i].Low, 5);
				DW.dEnter();
			}
			
			DW.dString("----------------------------------------------"); DW.dEnter();

			for(int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("RodStrongD",RodStrong.rod_D[i],5);
				DW.dWrite("RodStrongS",RodStrong.rod_S[i],5);
				DW.dWrite("RodStrongH",RodStrong.rod_H[i],5);
				DW.dWrite("RodStrongU",RodStrong.rod_U[i],5);
				DW.dEnter();
			}
			for(int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("RodJointD",Joint.JointKind.rod_D[i],3);
				DW.dWrite("RodJointS",Joint.JointKind.rod_S[i],3);
				DW.dWrite("RodJointH",Joint.JointKind.rod_H[i],3);
				DW.dWrite("RodJointU",Joint.JointKind.rod_U[i],3);
				DW.dEnter();
			}
			for(int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("KsaneNagasaD",Joint.KasaneNagasa.rod_D[i],3);
				DW.dWrite("KsaneNagasaS",Joint.KasaneNagasa.rod_S[i],3);
				DW.dWrite("KsaneNagasaH",Joint.KasaneNagasa.rod_H[i],3);
				DW.dWrite("KsaneNagasaU",Joint.KasaneNagasa.rod_U[i],3);
				DW.dEnter();
			}
			DW.dWrite("AssetsuChijimi",Joint.Hosei.AssetsuChijimi,5);
			DW.dWrite("KikaiNobi",Joint.Hosei.KikaiNobi,5);
			DW.dWrite("YousetsuNobi",Joint.Hosei.YousetsuNobi,5);
			DW.dEnter();
			for(int i=0;i<5;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("JointDistL1",Joint.Dist[i].L1,5);
				DW.dWrite("JointDistLen",Joint.Dist[i].len,5);
				DW.dEnter();
			}

			DW.dWrite("LadDistType", (int)Joint.LapJointDistType, 5);
			DW.dEnter();

			DW.dWrite("LengthLimitCtrl", (int)Joint.LengthLimitCtrl, 3);
			DW.dWrite("LengthLimit", Joint.LengthLimit, 10);
			DW.dWrite("HaraLengthLimitCtrl", (int)Joint.HARA_LengthLimitCtrl, 3);
			DW.dWrite("HaraLengthLimit", Joint.HARA_LengthLimit, 10);
			DW.dEnter();
			DW.dWrite("MachineMarume", (int)Joint.MachineMarume, 3);
			DW.dWrite("MachineEndRodMarume", Joint.MachineEndRodMarume, 3);
			DW.dEnter();
			DW.dWrite("AssetsuKeitigaiMode", (int)Joint.AssetsuKeitigai.Mode, 3);
			DW.dWrite("AssetsuKeitigaiLength", Joint.AssetsuKeitigai.Length, 5);
			DW.dEnter();

			DW.dWrite("JointPosSBaShita", (int)Joint.Position.SingleBase.Shita.type, 3);
			DW.dWrite("JointPosSBaUwa", (int)Joint.Position.SingleBase.Uwa.type, 3);
			DW.dEnter();
			DW.dWrite("JointPosBBaShita", (int)Joint.Position.BetaBase.Shita.type, 3);
			DW.dWrite("JointPosBBaUwa", (int)Joint.Position.BetaBase.Uwa.type, 3);
			DW.dEnter();
			DW.dWrite("JointPosStdShita", (int)Joint.Position.Standard.Shita.type, 3);
			DW.dWrite("JointPosStdUwa", (int)Joint.Position.Standard.Uwa.type, 3);
			DW.dEnter();
			DW.dWrite("JointPosKBaShita", (int)Joint.Position.KobariBase.Shita.type, 3);
			DW.dWrite("JointPosKBaUwa", (int)Joint.Position.KobariBase.Uwa.type, 3);
			DW.dEnter();
			DW.dWrite("JointPosKStdShita", (int)Joint.Position.KobariStandard.Shita.type, 3);
			DW.dWrite("JointPosKStdUwa", (int)Joint.Position.KobariStandard.Uwa.type, 3);
			DW.dEnter();
			DW.dWrite("JointSpanJointLimit", (int)Joint.SpanJointLimit, 5);
			DW.dEnter();

			for (int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("Mage180D",Mage.Mage180.rod_D[i],3);
				DW.dWrite("Mage180S",Mage.Mage180.rod_S[i],3);
				DW.dWrite("Mage180H",Mage.Mage180.rod_H[i],3);
				DW.dWrite("Mage180U",Mage.Mage180.rod_U[i],3);
				DW.dEnter();
			}
			for(int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("Mage135D",Mage.Mage135.rod_D[i],3);
				DW.dWrite("Mage135S",Mage.Mage135.rod_S[i],3);
				DW.dWrite("Mage135H",Mage.Mage135.rod_H[i],3);
				DW.dWrite("Mage135U",Mage.Mage135.rod_U[i],3);
				DW.dEnter();
			}
			for(int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("Mage90D",Mage.Mage90.rod_D[i],3);
				DW.dWrite("Mage90S",Mage.Mage90.rod_S[i],3);
				DW.dWrite("Mage90H",Mage.Mage90.rod_H[i],3);
				DW.dWrite("Mage90U",Mage.Mage90.rod_U[i],3);
				DW.dEnter();
			}

			for(int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("HbMage180D",Mage.HbMage180.rod_D[i],3);
				DW.dWrite("HbMage180S",Mage.HbMage180.rod_S[i],3);
				DW.dWrite("HbMage180H",Mage.HbMage180.rod_H[i],3);
				DW.dWrite("HbMage180U",Mage.HbMage180.rod_U[i],3);
				DW.dEnter();
			}
			for(int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("HbMage135D",Mage.HbMage135.rod_D[i],3);
				DW.dWrite("HbMage135S",Mage.HbMage135.rod_S[i],3);
				DW.dWrite("HbMage135H",Mage.HbMage135.rod_H[i],3);
				DW.dWrite("HbMage135U",Mage.HbMage135.rod_U[i],3);
				DW.dEnter();
			}
			for(int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("HbMage90D",Mage.HbMage90.rod_D[i],3);
				DW.dWrite("HbMage90S",Mage.HbMage90.rod_S[i],3);
				DW.dWrite("HbMage90H",Mage.HbMage90.rod_H[i],3);
				DW.dWrite("HbMage90U",Mage.HbMage90.rod_U[i],3);
				DW.dEnter();
			}

			for(int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("AncLenD",AncLen.rod_D[i],3);
				DW.dWrite("AncLenS",AncLen.rod_S[i],3);
				DW.dWrite("AncLenH",AncLen.rod_H[i],3);
				DW.dWrite("AncLenU",AncLen.rod_U[i],3);
				DW.dWrite("AncLenLenD", AncLen.Len_D[i], 3);
				DW.dWrite("AncLenLenS", AncLen.Len_S[i], 3);
				DW.dWrite("AncLenLenH", AncLen.Len_H[i], 3);
				DW.dWrite("AncLenLenU", AncLen.Len_U[i], 3);
				DW.dEnter();
			}

			for(int i=0;i<RODMAX;i++){
				DW.dWrite("count",i,3);
				DW.dWrite("DaboTanbuD",Mage.DaboTanbu.rod_D[i],3);
				DW.dWrite("DaboTanbuS",Mage.DaboTanbu.rod_S[i],3);
				DW.dWrite("DaboTanbuH",Mage.DaboTanbu.rod_H[i],3);
				DW.dWrite("DaboTanbuU",Mage.DaboTanbu.rod_U[i],3);
				DW.dEnter();
			}
			for (int i = 0; i < RODMAX; i++)
			{
				DW.dWrite("count", i, 3);
				DW.dWrite("DaboInsideD", Mage.DaboInside.rod_D[i], 3);
				DW.dWrite("DaboInsideS", Mage.DaboInside.rod_S[i], 3);
				DW.dWrite("DaboInsideH", Mage.DaboInside.rod_H[i], 3);
				DW.dWrite("DaboInsideU", Mage.DaboInside.rod_U[i], 3);
				DW.dEnter();
			}
			for (int i = 0; i < RODMAX; i++)
			{
				DW.dWrite("count", i, 3);
				DW.dWrite("OEMAnchorDaboD", Mage.OEMAnchorNobi.rod_D[i], 3);
				DW.dWrite("OEMAnchorDaboS", Mage.OEMAnchorNobi.rod_S[i], 3);
				DW.dWrite("OEMAnchorDaboH", Mage.OEMAnchorNobi.rod_H[i], 3);
				DW.dWrite("OEMAnchorDaboU", Mage.OEMAnchorNobi.rod_U[i], 3);
				DW.dEnter();
			}
			for (int i = 0; i < RODMAX; i++)
			{
				DW.dWrite("count", i, 3);
				DW.dWrite("OEMHookYotyouD", Mage.OEMHookYotyou.rod_D[i], 3);
				DW.dWrite("OEMHookYotyouS", Mage.OEMHookYotyou.rod_S[i], 3);
				DW.dWrite("OEMHookYotyouH", Mage.OEMHookYotyou.rod_H[i], 3);
				DW.dWrite("OEMHookYotyouU", Mage.OEMHookYotyou.rod_U[i], 3);
				DW.dEnter();
			}

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			// 定着板
			DW.dWrite("Teityakuban_Teityakuban", (int)Teityakuban.Teityakuban, 5);
			DW.dEnter();


			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//アンカータイプ
			#region Primary
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			//独立基礎
			DW.dWrite("AncSBaOutUwaPriType",AncType.SingleBase.Outside.Uwa.Primary.type,5);
			DW.dWrite("AncSBaOutUwaPriL1",AncType.SingleBase.Outside.Uwa.Primary.L1,5);
			DW.dWrite("AncSBaOutUwaPriL2",AncType.SingleBase.Outside.Uwa.Primary.L2,5);
			DW.dWrite("AncSBaOutUwaPriL3",AncType.SingleBase.Outside.Uwa.Primary.L3,5);
			DW.dWrite("AncSBaOutUwaPriLa", AncType.SingleBase.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncSBaOutUwaPriNige",AncType.SingleBase.Outside.Uwa.Primary.Nige,5);
			DW.dWrite("AncSBaOutUwaPriNigeType", (int)AncType.SingleBase.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSBaOutUwaSecType",AncType.SingleBase.Outside.Uwa.Secondary.type,5);
			DW.dWrite("AncSBaOutUwaSecL1",AncType.SingleBase.Outside.Uwa.Secondary.L1,5);
			DW.dWrite("AncSBaOutUwaSecL2",AncType.SingleBase.Outside.Uwa.Secondary.L2,5);
			DW.dWrite("AncSBaOutUwaSecL3",AncType.SingleBase.Outside.Uwa.Secondary.L3,5);
			DW.dWrite("AncSBaOutUwaSecLa", AncType.SingleBase.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSBaOutUwaSecNige",AncType.SingleBase.Outside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncSBaOutUwaSecNigeType", (int)AncType.SingleBase.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSBaOutShitaPriType",AncType.SingleBase.Outside.Shita.Primary.type,5);
			DW.dWrite("AncSBaOutShitaPriL1",AncType.SingleBase.Outside.Shita.Primary.L1,5);
			DW.dWrite("AncSBaOutShitaPriL2",AncType.SingleBase.Outside.Shita.Primary.L2,5);
			DW.dWrite("AncSBaOutShitaPriL3", AncType.SingleBase.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncSBaOutShitaPriLa", AncType.SingleBase.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncSBaOutShitaPriNige",AncType.SingleBase.Outside.Shita.Primary.Nige,5);
			DW.dWrite("AncSBaOutShitaPriNigeType", (int)AncType.SingleBase.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSBaOutShitaSecType",AncType.SingleBase.Outside.Shita.Secondary.type,5);
			DW.dWrite("AncSBaOutShitaSecL1",AncType.SingleBase.Outside.Shita.Secondary.L1,5);
			DW.dWrite("AncSBaOutShitaSecL2",AncType.SingleBase.Outside.Shita.Secondary.L2,5);
			DW.dWrite("AncSBaOutShitaSecL3", AncType.SingleBase.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSBaOutShitaSecLa", AncType.SingleBase.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncSBaOutShitaSecNige",AncType.SingleBase.Outside.Shita.Secondary.Nige,5);
			DW.dWrite("AncSBaOutShitaSecNigeType", (int)AncType.SingleBase.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSBaInUwaPriType",AncType.SingleBase.Inside.Uwa.Primary.type,5);
			DW.dWrite("AncSBaInUwaPriL1",AncType.SingleBase.Inside.Uwa.Primary.L1,5);
			DW.dWrite("AncSBaInUwaPriL2",AncType.SingleBase.Inside.Uwa.Primary.L2,5);
			DW.dWrite("AncSBaInUwaPriL3", AncType.SingleBase.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSBaInUwaPriLa", AncType.SingleBase.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncSBaInUwaPriNige",AncType.SingleBase.Inside.Uwa.Primary.Nige,5);
			DW.dWrite("AncSBaInUwaPriNigeType", (int)AncType.SingleBase.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSBaInUwaSecType",AncType.SingleBase.Inside.Uwa.Secondary.type,5);
			DW.dWrite("AncSBaInUwaSecL1",AncType.SingleBase.Inside.Uwa.Secondary.L1,5);
			DW.dWrite("AncSBaInUwaSecL2",AncType.SingleBase.Inside.Uwa.Secondary.L2,5);
			DW.dWrite("AncSBaInUwaSecL3", AncType.SingleBase.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSBaInUwaSecLa", AncType.SingleBase.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSBaInUwaSecNige",AncType.SingleBase.Inside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncSBaInUwaSecNigeType", (int)AncType.SingleBase.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSBaInShitaPriType",AncType.SingleBase.Inside.Shita.Primary.type,5);
			DW.dWrite("AncSBaInShitaPriL1",AncType.SingleBase.Inside.Shita.Primary.L1,5);
			DW.dWrite("AncSBaInShitaPriL2",AncType.SingleBase.Inside.Shita.Primary.L2,5);
			DW.dWrite("AncSBaInShitaPriL3", AncType.SingleBase.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncSBaInShitaPriLa", AncType.SingleBase.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncSBaInShitaPriNige",AncType.SingleBase.Inside.Shita.Primary.Nige,5);
			DW.dWrite("AncSBaInShitaPriNigeType", (int)AncType.SingleBase.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSBaInShitaSecType",AncType.SingleBase.Inside.Shita.Secondary.type,5);
			DW.dWrite("AncSBaInShitaSecL1",AncType.SingleBase.Inside.Shita.Secondary.L1,5);
			DW.dWrite("AncSBaInShitaSecL2",AncType.SingleBase.Inside.Shita.Secondary.L2,5);
			DW.dWrite("AncSBaInShitaSecL3", AncType.SingleBase.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSBaInShitaSecLa", AncType.SingleBase.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncSBaInShitaSecNige",AncType.SingleBase.Inside.Shita.Secondary.Nige,5);
			DW.dWrite("AncSBaInShitaSecNigeType", (int)AncType.SingleBase.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();

			//ベタ基礎
			DW.dWrite("AncBBaOutUwaPriType",AncType.BetaBase.Outside.Uwa.Primary.type,5);
			DW.dWrite("AncBBaOutUwaPriL1",AncType.BetaBase.Outside.Uwa.Primary.L1,5);
			DW.dWrite("AncBBaOutUwaPriL2",AncType.BetaBase.Outside.Uwa.Primary.L2,5);
			DW.dWrite("AncBBaOutUwaPriL3", AncType.BetaBase.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncBBaOutUwaPriLa", AncType.BetaBase.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncBBaOutUwaPriNige",AncType.BetaBase.Outside.Uwa.Primary.Nige,5);
			DW.dWrite("AncBBaOutUwaPriNigeType", (int)AncType.BetaBase.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncBBaOutUwaSecType",AncType.BetaBase.Outside.Uwa.Secondary.type,5);
			DW.dWrite("AncBBaOutUwaSecL1",AncType.BetaBase.Outside.Uwa.Secondary.L1,5);
			DW.dWrite("AncBBaOutUwaSecL2",AncType.BetaBase.Outside.Uwa.Secondary.L2,5);
			DW.dWrite("AncBBaOutUwaSecL3", AncType.BetaBase.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncBBaOutUwaSecLa", AncType.BetaBase.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncBBaOutUwaSecNige",AncType.BetaBase.Outside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncBBaOutUwaSecNigeType", (int)AncType.BetaBase.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncBBaOutShitaPriType",AncType.BetaBase.Outside.Shita.Primary.type,5);
			DW.dWrite("AncBBaOutShitaPriL1",AncType.BetaBase.Outside.Shita.Primary.L1,5);
			DW.dWrite("AncBBaOutShitaPriL2",AncType.BetaBase.Outside.Shita.Primary.L2,5);
			DW.dWrite("AncBBaOutShitaPriL3", AncType.BetaBase.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncBBaOutShitaPriLa", AncType.BetaBase.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncBBaOutShitaPriNige",AncType.BetaBase.Outside.Shita.Primary.Nige,5);
			DW.dWrite("AncBBaOutShitaPriNigeType", (int)AncType.BetaBase.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncBBaOutShitaSecType",AncType.BetaBase.Outside.Shita.Secondary.type,5);
			DW.dWrite("AncBBaOutShitaSecL1",AncType.BetaBase.Outside.Shita.Secondary.L1,5);
			DW.dWrite("AncBBaOutShitaSecL2",AncType.BetaBase.Outside.Shita.Secondary.L2,5);
			DW.dWrite("AncBBaOutShitaSecL3", AncType.BetaBase.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncBBaOutShitaSecLa", AncType.BetaBase.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncBBaOutShitaSecNige",AncType.BetaBase.Outside.Shita.Secondary.Nige,5);
			DW.dWrite("AncBBaOutShitaSecNigeType", (int)AncType.BetaBase.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncBBaInUwaPriType",AncType.BetaBase.Inside.Uwa.Primary.type,5);
			DW.dWrite("AncBBaInUwaPriL1",AncType.BetaBase.Inside.Uwa.Primary.L1,5);
			DW.dWrite("AncBBaInUwaPriL2",AncType.BetaBase.Inside.Uwa.Primary.L2,5);
			DW.dWrite("AncBBaInUwaPriL3", AncType.BetaBase.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncBBaInUwaPriLa", AncType.BetaBase.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncBBaInUwaPriNige",AncType.BetaBase.Inside.Uwa.Primary.Nige,5);
			DW.dWrite("AncBBaInUwaPriNigeType", (int)AncType.BetaBase.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncBBaInUwaSecType",AncType.BetaBase.Inside.Uwa.Secondary.type,5);
			DW.dWrite("AncBBaInUwaSecL1",AncType.BetaBase.Inside.Uwa.Secondary.L1,5);
			DW.dWrite("AncBBaInUwaSecL2",AncType.BetaBase.Inside.Uwa.Secondary.L2,5);
			DW.dWrite("AncBBaInUwaSecL3", AncType.BetaBase.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncBBaInUwaSecLa", AncType.BetaBase.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncBBaInUwaSecNige",AncType.BetaBase.Inside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncBBaInUwaSecNigeType", (int)AncType.BetaBase.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncBBaInShitaPriType",AncType.BetaBase.Inside.Shita.Primary.type,5);
			DW.dWrite("AncBBaInShitaPriL1",AncType.BetaBase.Inside.Shita.Primary.L1,5);
			DW.dWrite("AncBBaInShitaPriL2",AncType.BetaBase.Inside.Shita.Primary.L2,5);
			DW.dWrite("AncBBaInShitaPriL3", AncType.BetaBase.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncBBaInShitaPriLa", AncType.BetaBase.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncBBaInShitaPriNige",AncType.BetaBase.Inside.Shita.Primary.Nige,5);
			DW.dWrite("AncBBaInShitaPriNigeType", (int)AncType.BetaBase.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncBBaInShitaSecType",AncType.BetaBase.Inside.Shita.Secondary.type,5);
			DW.dWrite("AncBBaInShitaSecL1",AncType.BetaBase.Inside.Shita.Secondary.L1,5);
			DW.dWrite("AncBBaInShitaSecL2",AncType.BetaBase.Inside.Shita.Secondary.L2,5);
			DW.dWrite("AncBBaInShitaSecL3", AncType.BetaBase.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncBBaInShitaSecLa", AncType.BetaBase.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncBBaInShitaSecNige",AncType.BetaBase.Inside.Shita.Secondary.Nige,5);
			DW.dWrite("AncBBaInShitaSecNigeType", (int)AncType.BetaBase.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			
			//一般階
			DW.dWrite("AncStdOutUwaPriType",AncType.Standard.Outside.Uwa.Primary.type,5);
			DW.dWrite("AncStdOutUwaPriL1",AncType.Standard.Outside.Uwa.Primary.L1,5);
			DW.dWrite("AncStdOutUwaPriL2",AncType.Standard.Outside.Uwa.Primary.L2,5);
			DW.dWrite("AncStdOutUwaPriL3", AncType.Standard.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncStdOutUwaPriLa", AncType.Standard.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncStdOutUwaPriNige",AncType.Standard.Outside.Uwa.Primary.Nige,5);
			DW.dWrite("AncStdOutUwaPriNigeType", (int)AncType.Standard.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncStdOutUwaSecType",AncType.Standard.Outside.Uwa.Secondary.type,5);
			DW.dWrite("AncStdOutUwaSecL1",AncType.Standard.Outside.Uwa.Secondary.L1,5);
			DW.dWrite("AncStdOutUwaSecL2",AncType.Standard.Outside.Uwa.Secondary.L2,5);
			DW.dWrite("AncStdOutUwaSecL3", AncType.Standard.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncStdOutUwaSecLa", AncType.Standard.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncStdOutUwaSecNige",AncType.Standard.Outside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncStdOutUwaSecNigeType", (int)AncType.Standard.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncStdOutShitaPriType",AncType.Standard.Outside.Shita.Primary.type,5);
			DW.dWrite("AncStdOutShitaPriL1",AncType.Standard.Outside.Shita.Primary.L1,5);
			DW.dWrite("AncStdOutShitaPriL2",AncType.Standard.Outside.Shita.Primary.L2,5);
			DW.dWrite("AncStdOutShitaPriL3", AncType.Standard.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncStdOutShitaPriLa", AncType.Standard.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncStdOutShitaPriNige",AncType.Standard.Outside.Shita.Primary.Nige,5);
			DW.dWrite("AncStdOutShitaPriNigeType", (int)AncType.Standard.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncStdOutShitaSecType",AncType.Standard.Outside.Shita.Secondary.type,5);
			DW.dWrite("AncStdOutShitaSecL1",AncType.Standard.Outside.Shita.Secondary.L1,5);
			DW.dWrite("AncStdOutShitaSecL2",AncType.Standard.Outside.Shita.Secondary.L2,5);
			DW.dWrite("AncStdOutShitaSecL3", AncType.Standard.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncStdOutShitaSecLa", AncType.Standard.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncStdOutShitaSecNige",AncType.Standard.Outside.Shita.Secondary.Nige,5);
			DW.dWrite("AncStdOutShitaSecNigeType", (int)AncType.Standard.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncStdInUwaPriType",AncType.Standard.Inside.Uwa.Primary.type,5);
			DW.dWrite("AncStdInUwaPriL1",AncType.Standard.Inside.Uwa.Primary.L1,5);
			DW.dWrite("AncStdInUwaPriL2",AncType.Standard.Inside.Uwa.Primary.L2,5);
			DW.dWrite("AncStdInUwaPriL3", AncType.Standard.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncStdInUwaPriLa", AncType.Standard.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncStdInUwaPriNige",AncType.Standard.Inside.Uwa.Primary.Nige,5);
			DW.dWrite("AncStdInUwaPriNigeType", (int)AncType.Standard.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncStdInUwaSecType",AncType.Standard.Inside.Uwa.Secondary.type,5);
			DW.dWrite("AncStdInUwaSecL1",AncType.Standard.Inside.Uwa.Secondary.L1,5);
			DW.dWrite("AncStdInUwaSecL2",AncType.Standard.Inside.Uwa.Secondary.L2,5);
			DW.dWrite("AncStdInUwaSecL3", AncType.Standard.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncStdInUwaSecLa", AncType.Standard.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncStdInUwaSecNige",AncType.Standard.Inside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncStdInUwaSecNigeType", (int)AncType.Standard.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncStdInShitaPriType",AncType.Standard.Inside.Shita.Primary.type,5);
			DW.dWrite("AncStdInShitaPriL1",AncType.Standard.Inside.Shita.Primary.L1,5);
			DW.dWrite("AncStdInShitaPriL2",AncType.Standard.Inside.Shita.Primary.L2,5);
			DW.dWrite("AncStdInShitaPriL3", AncType.Standard.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncStdInShitaPriLa", AncType.Standard.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncStdInShitaPriNige",AncType.Standard.Inside.Shita.Primary.Nige,5);
			DW.dWrite("AncStdInShitaPriNigeType", (int)AncType.Standard.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncStdInShitaSecType",AncType.Standard.Inside.Shita.Secondary.type,5);
			DW.dWrite("AncStdInShitaSecL1",AncType.Standard.Inside.Shita.Secondary.L1,5);
			DW.dWrite("AncStdInShitaSecL2",AncType.Standard.Inside.Shita.Secondary.L2,5);
			DW.dWrite("AncStdInShitaSecL3", AncType.Standard.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncStdInShitaSecLa", AncType.Standard.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncStdInShitaSecNige",AncType.Standard.Inside.Shita.Secondary.Nige,5);
			DW.dWrite("AncStdInShitaSecNigeType", (int)AncType.Standard.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			
			//最上階
			DW.dWrite("AncHiOutUwaPriType",AncType.Hight.Outside.Uwa.Primary.type,5);
			DW.dWrite("AncHiOutUwaPriL1",AncType.Hight.Outside.Uwa.Primary.L1,5);
			DW.dWrite("AncHiOutUwaPriL2",AncType.Hight.Outside.Uwa.Primary.L2,5);
			DW.dWrite("AncHiOutUwaPriL3", AncType.Hight.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncHiOutUwaPriLa", AncType.Hight.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncHiOutUwaPriNige",AncType.Hight.Outside.Uwa.Primary.Nige,5);
			DW.dWrite("AncHiOutUwaPriNigeType", (int)AncType.Hight.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncHiOutUwaSecType",AncType.Hight.Outside.Uwa.Secondary.type,5);
			DW.dWrite("AncHiOutUwaSecL1",AncType.Hight.Outside.Uwa.Secondary.L1,5);
			DW.dWrite("AncHiOutUwaSecL2",AncType.Hight.Outside.Uwa.Secondary.L2,5);
			DW.dWrite("AncHiOutUwaSecL3", AncType.Hight.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncHiOutUwaSecLa", AncType.Hight.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncHiOutUwaSecNige",AncType.Hight.Outside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncHiOutUwaSecNigeType", (int)AncType.Hight.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncHiOutShitaPriType",AncType.Hight.Outside.Shita.Primary.type,5);
			DW.dWrite("AncHiOutShitaPriL1",AncType.Hight.Outside.Shita.Primary.L1,5);
			DW.dWrite("AncHiOutShitaPriL2",AncType.Hight.Outside.Shita.Primary.L2,5);
			DW.dWrite("AncHiOutShitaPriL3", AncType.Hight.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncHiOutShitaPriLa", AncType.Hight.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncHiOutShitaPriNige",AncType.Hight.Outside.Shita.Primary.Nige,5);
			DW.dWrite("AncHiOutShitaPriNigeType", (int)AncType.Hight.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncHiOutShitaSecType",AncType.Hight.Outside.Shita.Secondary.type,5);
			DW.dWrite("AncHiOutShitaSecL1",AncType.Hight.Outside.Shita.Secondary.L1,5);
			DW.dWrite("AncHiOutShitaSecL2",AncType.Hight.Outside.Shita.Secondary.L2,5);
			DW.dWrite("AncHiOutShitaSecL3", AncType.Hight.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncHiOutShitaSecLa", AncType.Hight.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncHiOutShitaSecNige",AncType.Hight.Outside.Shita.Secondary.Nige,5);
			DW.dWrite("AncHiOutShitaSecNigeType", (int)AncType.Hight.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncHiInUwaPriType",AncType.Hight.Inside.Uwa.Primary.type,5);
			DW.dWrite("AncHiInUwaPriL1",AncType.Hight.Inside.Uwa.Primary.L1,5);
			DW.dWrite("AncHiInUwaPriL2",AncType.Hight.Inside.Uwa.Primary.L2,5);
			DW.dWrite("AncHiInUwaPriL3", AncType.Hight.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncHiInUwaPriLa", AncType.Hight.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncHiInUwaPriNige",AncType.Hight.Inside.Uwa.Primary.Nige,5);
			DW.dWrite("AncHiInUwaPriNigeType", (int)AncType.Hight.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncHiInUwaSecType",AncType.Hight.Inside.Uwa.Secondary.type,5);
			DW.dWrite("AncHiInUwaSecL1",AncType.Hight.Inside.Uwa.Secondary.L1,5);
			DW.dWrite("AncHiInUwaSecL2",AncType.Hight.Inside.Uwa.Secondary.L2,5);
			DW.dWrite("AncHiInUwaSecL3", AncType.Hight.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncHiInUwaSecLa", AncType.Hight.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncHiInUwaSecNige",AncType.Hight.Inside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncHiInUwaSecNigeType", (int)AncType.Hight.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncHiInShitaPriType",AncType.Hight.Inside.Shita.Primary.type,5);
			DW.dWrite("AncHiInShitaPriL1",AncType.Hight.Inside.Shita.Primary.L1,5);
			DW.dWrite("AncHiInShitaPriL2",AncType.Hight.Inside.Shita.Primary.L2,5);
			DW.dWrite("AncHiInShitaPriL3", AncType.Hight.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncHiInShitaPriLa", AncType.Hight.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncHiInShitaPriNige",AncType.Hight.Inside.Shita.Primary.Nige,5);
			DW.dWrite("AncHiInShitaPriNigeType", (int)AncType.Hight.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncHiInShitaSecType",AncType.Hight.Inside.Shita.Secondary.type,5);
			DW.dWrite("AncHiInShitaSecL1",AncType.Hight.Inside.Shita.Secondary.L1,5);
			DW.dWrite("AncHiInShitaSecL2",AncType.Hight.Inside.Shita.Secondary.L2,5);
			DW.dWrite("AncHiInShitaSecL3", AncType.Hight.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncHiInShitaSecLa", AncType.Hight.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncHiInShitaSecNige",AncType.Hight.Inside.Shita.Secondary.Nige,5);
			DW.dWrite("AncHiInShitaSecNigeType", (int)AncType.Hight.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			
			DW.dString("-----------------------"); DW.dEnter();
			//基礎小梁
			DW.dWrite("AncKBaOutUwaPriType",AncType.KobariBase.Outside.Uwa.Primary.type,5);
			DW.dWrite("AncKBaOutUwaPriL1",AncType.KobariBase.Outside.Uwa.Primary.L1,5);
			DW.dWrite("AncKBaOutUwaPriL2",AncType.KobariBase.Outside.Uwa.Primary.L2,5);
			DW.dWrite("AncKBaOutUwaPriL3", AncType.KobariBase.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncKBaOutUwaPriLa", AncType.KobariBase.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncKBaOutUwaPriNige",AncType.KobariBase.Outside.Uwa.Primary.Nige,5);
			DW.dWrite("AncKBaOutUwaPriNigeType", (int)AncType.KobariBase.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKBaOutUwaSecType",AncType.KobariBase.Outside.Uwa.Secondary.type,5);
			DW.dWrite("AncKBaOutUwaSecL1",AncType.KobariBase.Outside.Uwa.Secondary.L1,5);
			DW.dWrite("AncKBaOutUwaSecL2",AncType.KobariBase.Outside.Uwa.Secondary.L2,5);
			DW.dWrite("AncKBaOutUwaSecL3", AncType.KobariBase.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncKBaOutUwaSecLa", AncType.KobariBase.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncKBaOutUwaSecNige",AncType.KobariBase.Outside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncKBaOutUwaSecNigeType", (int)AncType.KobariBase.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKBaOutShitaPriType",AncType.KobariBase.Outside.Shita.Primary.type,5);
			DW.dWrite("AncKBaOutShitaPriL1",AncType.KobariBase.Outside.Shita.Primary.L1,5);
			DW.dWrite("AncKBaOutShitaPriL2",AncType.KobariBase.Outside.Shita.Primary.L2,5);
			DW.dWrite("AncKBaOutShitaPriL3", AncType.KobariBase.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncKBaOutShitaPriLa", AncType.KobariBase.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncKBaOutShitaPriNige",AncType.KobariBase.Outside.Shita.Primary.Nige,5);
			DW.dWrite("AncKBaOutShitaPriNigeType", (int)AncType.KobariBase.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKBaOutShitaSecType",AncType.KobariBase.Outside.Shita.Secondary.type,5);
			DW.dWrite("AncKBaOutShitaSecL1",AncType.KobariBase.Outside.Shita.Secondary.L1,5);
			DW.dWrite("AncKBaOutShitaSecL2",AncType.KobariBase.Outside.Shita.Secondary.L2,5);
			DW.dWrite("AncKBaOutShitaSecL3", AncType.KobariBase.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncKBaOutShitaSecLa", AncType.KobariBase.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncKBaOutShitaSecNige",AncType.KobariBase.Outside.Shita.Secondary.Nige,5);
			DW.dWrite("AncKBaOutShitaSecNigeType", (int)AncType.KobariBase.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKBaInUwaPriType",AncType.KobariBase.Inside.Uwa.Primary.type,5);
			DW.dWrite("AncKBaInUwaPriL1",AncType.KobariBase.Inside.Uwa.Primary.L1,5);
			DW.dWrite("AncKBaInUwaPriL2",AncType.KobariBase.Inside.Uwa.Primary.L2,5);
			DW.dWrite("AncKBaInUwaPriL3", AncType.KobariBase.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncKBaInUwaPriLa", AncType.KobariBase.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncKBaInUwaPriNige",AncType.KobariBase.Inside.Uwa.Primary.Nige,5);
			DW.dWrite("AncKBaInUwaPriNigeType", (int)AncType.KobariBase.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKBaInUwaSecType",AncType.KobariBase.Inside.Uwa.Secondary.type,5);
			DW.dWrite("AncKBaInUwaSecL1",AncType.KobariBase.Inside.Uwa.Secondary.L1,5);
			DW.dWrite("AncKBaInUwaSecL2",AncType.KobariBase.Inside.Uwa.Secondary.L2,5);
			DW.dWrite("AncKBaInUwaSecL3", AncType.KobariBase.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncKBaInUwaSecLa", AncType.KobariBase.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncKBaInUwaSecNige",AncType.KobariBase.Inside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncKBaInUwaSecNigeType", (int)AncType.KobariBase.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKBaInShitaPriType",AncType.KobariBase.Inside.Shita.Primary.type,5);
			DW.dWrite("AncKBaInShitaPriL1",AncType.KobariBase.Inside.Shita.Primary.L1,5);
			DW.dWrite("AncKBaInShitaPriL2",AncType.KobariBase.Inside.Shita.Primary.L2,5);
			DW.dWrite("AncKBaInShitaPriL3", AncType.KobariBase.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncKBaInShitaPriLa", AncType.KobariBase.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncKBaInShitaPriNige",AncType.KobariBase.Inside.Shita.Primary.Nige,5);
			DW.dWrite("AncKBaInShitaPriNigeType", (int)AncType.KobariBase.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKBaInShitaSecType",AncType.KobariBase.Inside.Shita.Secondary.type,5);
			DW.dWrite("AncKBaInShitaSecL1",AncType.KobariBase.Inside.Shita.Secondary.L1,5);
			DW.dWrite("AncKBaInShitaSecL2",AncType.KobariBase.Inside.Shita.Secondary.L2,5);
			DW.dWrite("AncKBaInShitaSecL3", AncType.KobariBase.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncKBaInShitaSecLa", AncType.KobariBase.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncKBaInShitaSecNige",AncType.KobariBase.Inside.Shita.Secondary.Nige,5);
			DW.dWrite("AncKBaInShitaSecNigeType", (int)AncType.KobariBase.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			
			//一般階小梁
			DW.dWrite("AncKStdOutUwaPriType",AncType.KobariStandard.Outside.Uwa.Primary.type,5);
			DW.dWrite("AncKStdOutUwaPriL1",AncType.KobariStandard.Outside.Uwa.Primary.L1,5);
			DW.dWrite("AncKStdOutUwaPriL2",AncType.KobariStandard.Outside.Uwa.Primary.L2,5);
			DW.dWrite("AncKStdOutUwaPriL3", AncType.KobariStandard.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncKStdOutUwaPriLa", AncType.KobariStandard.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncKStdOutUwaPriNige",AncType.KobariStandard.Outside.Uwa.Primary.Nige,5);
			DW.dWrite("AncKStdOutUwaPriNigeType", (int)AncType.KobariStandard.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKStdOutUwaSecType",AncType.KobariStandard.Outside.Uwa.Secondary.type,5);
			DW.dWrite("AncKStdOutUwaSecL1",AncType.KobariStandard.Outside.Uwa.Secondary.L1,5);
			DW.dWrite("AncKStdOutUwaSecL2",AncType.KobariStandard.Outside.Uwa.Secondary.L2,5);
			DW.dWrite("AncKStdOutUwaSecL3", AncType.KobariStandard.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncKStdOutUwaSecLa", AncType.KobariStandard.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncKStdOutUwaSecNige",AncType.KobariStandard.Outside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncKStdOutUwaSecNigeType", (int)AncType.KobariStandard.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKStdOutShitaPriType",AncType.KobariStandard.Outside.Shita.Primary.type,5);
			DW.dWrite("AncKStdOutShitaPriL1",AncType.KobariStandard.Outside.Shita.Primary.L1,5);
			DW.dWrite("AncKStdOutShitaPriL2",AncType.KobariStandard.Outside.Shita.Primary.L2,5);
			DW.dWrite("AncKStdOutShitaPriL3", AncType.KobariStandard.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncKStdOutShitaPriLa", AncType.KobariStandard.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncKStdOutShitaPriNige",AncType.KobariStandard.Outside.Shita.Primary.Nige,5);
			DW.dWrite("AncKStdOutShitaPriNigeType", (int)AncType.KobariStandard.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKStdOutShitaSecType",AncType.KobariStandard.Outside.Shita.Secondary.type,5);
			DW.dWrite("AncKStdOutShitaSecL1",AncType.KobariStandard.Outside.Shita.Secondary.L1,5);
			DW.dWrite("AncKStdOutShitaSecL2",AncType.KobariStandard.Outside.Shita.Secondary.L2,5);
			DW.dWrite("AncKStdOutShitaSecL3", AncType.KobariStandard.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncKStdOutShitaSecLa", AncType.KobariStandard.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncKStdOutShitaSecNige",AncType.KobariStandard.Outside.Shita.Secondary.Nige,5);
			DW.dWrite("AncKStdOutShitaSecNigeType", (int)AncType.KobariStandard.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKStdInUwaPriType",AncType.KobariStandard.Inside.Uwa.Primary.type,5);
			DW.dWrite("AncKStdInUwaPriL1",AncType.KobariStandard.Inside.Uwa.Primary.L1,5);
			DW.dWrite("AncKStdInUwaPriL2",AncType.KobariStandard.Inside.Uwa.Primary.L2,5);
			DW.dWrite("AncKStdInUwaPriL3", AncType.KobariStandard.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncKStdInUwaPriLa", AncType.KobariStandard.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncKStdInUwaPriNige",AncType.KobariStandard.Inside.Uwa.Primary.Nige,5);
			DW.dWrite("AncKStdInUwaPriNigeType", (int)AncType.KobariStandard.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKStdInUwaSecType",AncType.KobariStandard.Inside.Uwa.Secondary.type,5);
			DW.dWrite("AncKStdInUwaSecL1",AncType.KobariStandard.Inside.Uwa.Secondary.L1,5);
			DW.dWrite("AncKStdInUwaSecL2",AncType.KobariStandard.Inside.Uwa.Secondary.L2,5);
			DW.dWrite("AncKStdInUwaSecL3", AncType.KobariStandard.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncKStdInUwaSecLa", AncType.KobariStandard.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncKStdInUwaSecNige",AncType.KobariStandard.Inside.Uwa.Secondary.Nige,5);
			DW.dWrite("AncKStdInUwaSecNigeType", (int)AncType.KobariStandard.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKStdInShitaPriType",AncType.KobariStandard.Inside.Shita.Primary.type,5);
			DW.dWrite("AncKStdInShitaPriL1",AncType.KobariStandard.Inside.Shita.Primary.L1,5);
			DW.dWrite("AncKStdInShitaPriL2",AncType.KobariStandard.Inside.Shita.Primary.L2,5);
			DW.dWrite("AncKStdInShitaPriL3", AncType.KobariStandard.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncKStdInShitaPriLa", AncType.KobariStandard.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncKStdInShitaPriNige",AncType.KobariStandard.Inside.Shita.Primary.Nige,5);
			DW.dWrite("AncKStdInShitaPriNigeType", (int)AncType.KobariStandard.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncKStdInShitaSecType",AncType.KobariStandard.Inside.Shita.Secondary.type,5);
			DW.dWrite("AncKStdInShitaSecL1",AncType.KobariStandard.Inside.Shita.Secondary.L1,5);
			DW.dWrite("AncKStdInShitaSecL2",AncType.KobariStandard.Inside.Shita.Secondary.L2,5);
			DW.dWrite("AncKStdInShitaSecL3", AncType.KobariStandard.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncKStdInShitaSecLa", AncType.KobariStandard.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncKStdInShitaSecNige",AncType.KobariStandard.Inside.Shita.Secondary.Nige,5);
			DW.dWrite("AncKStdInShitaSecNigeType", (int)AncType.KobariStandard.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			#endregion

			#region Secondary
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			//独立基礎
			DW.dWrite("AncSecondarySBaOutUwaPriType", AncTypeSecondary.SingleBase.Outside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondarySBaOutUwaPriL1", AncTypeSecondary.SingleBase.Outside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondarySBaOutUwaPriL2", AncTypeSecondary.SingleBase.Outside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondarySBaOutUwaPriL3", AncTypeSecondary.SingleBase.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondarySBaOutUwaPriLa", AncTypeSecondary.SingleBase.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondarySBaOutUwaPriNige", AncTypeSecondary.SingleBase.Outside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondarySBaOutUwaPriNigeType", (int)AncTypeSecondary.SingleBase.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondarySBaOutUwaSecType", AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondarySBaOutUwaSecL1", AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondarySBaOutUwaSecL2", AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondarySBaOutUwaSecL3", AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondarySBaOutUwaSecLa", AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondarySBaOutUwaSecNige", AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondarySBaOutUwaSecNigeType", (int)AncTypeSecondary.SingleBase.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondarySBaOutShitaPriType", AncTypeSecondary.SingleBase.Outside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondarySBaOutShitaPriL1", AncTypeSecondary.SingleBase.Outside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondarySBaOutShitaPriL2", AncTypeSecondary.SingleBase.Outside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondarySBaOutShitaPriL3", AncTypeSecondary.SingleBase.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondarySBaOutShitaPriLa", AncTypeSecondary.SingleBase.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondarySBaOutShitaPriNige", AncTypeSecondary.SingleBase.Outside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondarySBaOutShitaPriNigeType", (int)AncTypeSecondary.SingleBase.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondarySBaOutShitaSecType", AncTypeSecondary.SingleBase.Outside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondarySBaOutShitaSecL1", AncTypeSecondary.SingleBase.Outside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondarySBaOutShitaSecL2", AncTypeSecondary.SingleBase.Outside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondarySBaOutShitaSecL3", AncTypeSecondary.SingleBase.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondarySBaOutShitaSecLa", AncTypeSecondary.SingleBase.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondarySBaOutShitaSecNige", AncTypeSecondary.SingleBase.Outside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondarySBaOutShitaSecNigeType", (int)AncTypeSecondary.SingleBase.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondarySBaInUwaPriType", AncTypeSecondary.SingleBase.Inside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondarySBaInUwaPriL1", AncTypeSecondary.SingleBase.Inside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondarySBaInUwaPriL2", AncTypeSecondary.SingleBase.Inside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondarySBaInUwaPriL3", AncTypeSecondary.SingleBase.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondarySBaInUwaPriLa", AncTypeSecondary.SingleBase.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondarySBaInUwaPriNige", AncTypeSecondary.SingleBase.Inside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondarySBaInUwaPriNigeType", (int)AncTypeSecondary.SingleBase.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondarySBaInUwaSecType", AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondarySBaInUwaSecL1", AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondarySBaInUwaSecL2", AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondarySBaInUwaSecL3", AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondarySBaInUwaSecLa", AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondarySBaInUwaSecNige", AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondarySBaInUwaSecNigeType", (int)AncTypeSecondary.SingleBase.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondarySBaInShitaPriType", AncTypeSecondary.SingleBase.Inside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondarySBaInShitaPriL1", AncTypeSecondary.SingleBase.Inside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondarySBaInShitaPriL2", AncTypeSecondary.SingleBase.Inside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondarySBaInShitaPriL3", AncTypeSecondary.SingleBase.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondarySBaInShitaPriLa", AncTypeSecondary.SingleBase.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondarySBaInShitaPriNige", AncTypeSecondary.SingleBase.Inside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondarySBaInShitaPriNigeType", (int)AncTypeSecondary.SingleBase.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondarySBaInShitaSecType", AncTypeSecondary.SingleBase.Inside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondarySBaInShitaSecL1", AncTypeSecondary.SingleBase.Inside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondarySBaInShitaSecL2", AncTypeSecondary.SingleBase.Inside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondarySBaInShitaSecL3", AncTypeSecondary.SingleBase.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondarySBaInShitaSecLa", AncTypeSecondary.SingleBase.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondarySBaInShitaSecNige", AncTypeSecondary.SingleBase.Inside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondarySBaInShitaSecNigeType", (int)AncTypeSecondary.SingleBase.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();

			//ベタ基礎
			DW.dWrite("AncSecondaryBBaOutUwaPriType", AncTypeSecondary.BetaBase.Outside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondaryBBaOutUwaPriL1", AncTypeSecondary.BetaBase.Outside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondaryBBaOutUwaPriL2", AncTypeSecondary.BetaBase.Outside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondaryBBaOutUwaPriL3", AncTypeSecondary.BetaBase.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondaryBBaOutUwaPriLa", AncTypeSecondary.BetaBase.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondaryBBaOutUwaPriNige", AncTypeSecondary.BetaBase.Outside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondaryBBaOutUwaPriNigeType", (int)AncTypeSecondary.BetaBase.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryBBaOutUwaSecType", AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondaryBBaOutUwaSecL1", AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondaryBBaOutUwaSecL2", AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondaryBBaOutUwaSecL3", AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondaryBBaOutUwaSecLa", AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondaryBBaOutUwaSecNige", AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryBBaOutUwaSecNigeType", (int)AncTypeSecondary.BetaBase.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryBBaOutShitaPriType", AncTypeSecondary.BetaBase.Outside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondaryBBaOutShitaPriL1", AncTypeSecondary.BetaBase.Outside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondaryBBaOutShitaPriL2", AncTypeSecondary.BetaBase.Outside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondaryBBaOutShitaPriL3", AncTypeSecondary.BetaBase.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondaryBBaOutShitaPriLa", AncTypeSecondary.BetaBase.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondaryBBaOutShitaPriNige", AncTypeSecondary.BetaBase.Outside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondaryBBaOutShitaPriNigeType", (int)AncTypeSecondary.BetaBase.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryBBaOutShitaSecType", AncTypeSecondary.BetaBase.Outside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondaryBBaOutShitaSecL1", AncTypeSecondary.BetaBase.Outside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondaryBBaOutShitaSecL2", AncTypeSecondary.BetaBase.Outside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondaryBBaOutShitaSecL3", AncTypeSecondary.BetaBase.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondaryBBaOutShitaSecLa", AncTypeSecondary.BetaBase.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondaryBBaOutShitaSecNige", AncTypeSecondary.BetaBase.Outside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryBBaOutShitaSecNigeType", (int)AncTypeSecondary.BetaBase.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryBBaInUwaPriType", AncTypeSecondary.BetaBase.Inside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondaryBBaInUwaPriL1", AncTypeSecondary.BetaBase.Inside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondaryBBaInUwaPriL2", AncTypeSecondary.BetaBase.Inside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondaryBBaInUwaPriL3", AncTypeSecondary.BetaBase.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondaryBBaInUwaPriLa", AncTypeSecondary.BetaBase.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondaryBBaInUwaPriNige", AncTypeSecondary.BetaBase.Inside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondaryBBaInUwaPriNigeType", (int)AncTypeSecondary.BetaBase.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryBBaInUwaSecType", AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondaryBBaInUwaSecL1", AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondaryBBaInUwaSecL2", AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondaryBBaInUwaSecL3", AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondaryBBaInUwaSecLa", AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondaryBBaInUwaSecNige", AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryBBaInUwaSecNigeType", (int)AncTypeSecondary.BetaBase.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryBBaInShitaPriType", AncTypeSecondary.BetaBase.Inside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondaryBBaInShitaPriL1", AncTypeSecondary.BetaBase.Inside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondaryBBaInShitaPriL2", AncTypeSecondary.BetaBase.Inside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondaryBBaInShitaPriL3", AncTypeSecondary.BetaBase.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondaryBBaInShitaPriLa", AncTypeSecondary.BetaBase.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondaryBBaInShitaPriNige", AncTypeSecondary.BetaBase.Inside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondaryBBaInShitaPriNigeType", (int)AncTypeSecondary.BetaBase.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryBBaInShitaSecType", AncTypeSecondary.BetaBase.Inside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondaryBBaInShitaSecL1", AncTypeSecondary.BetaBase.Inside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondaryBBaInShitaSecL2", AncTypeSecondary.BetaBase.Inside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondaryBBaInShitaSecL3", AncTypeSecondary.BetaBase.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondaryBBaInShitaSecLa", AncTypeSecondary.BetaBase.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondaryBBaInShitaSecNige", AncTypeSecondary.BetaBase.Inside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryBBaInShitaSecNigeType", (int)AncTypeSecondary.BetaBase.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();

			//一般階
			DW.dWrite("AncSecondaryStdOutUwaPriType", AncTypeSecondary.Standard.Outside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondaryStdOutUwaPriL1", AncTypeSecondary.Standard.Outside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondaryStdOutUwaPriL2", AncTypeSecondary.Standard.Outside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondaryStdOutUwaPriL3", AncTypeSecondary.Standard.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondaryStdOutUwaPriLa", AncTypeSecondary.Standard.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondaryStdOutUwaPriNige", AncTypeSecondary.Standard.Outside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondaryStdOutUwaPriNigeType", (int)AncTypeSecondary.Standard.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryStdOutUwaSecType", AncTypeSecondary.Standard.Outside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondaryStdOutUwaSecL1", AncTypeSecondary.Standard.Outside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondaryStdOutUwaSecL2", AncTypeSecondary.Standard.Outside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondaryStdOutUwaSecL3", AncTypeSecondary.Standard.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondaryStdOutUwaSecLa", AncTypeSecondary.Standard.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondaryStdOutUwaSecNige", AncTypeSecondary.Standard.Outside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryStdOutUwaSecNigeType", (int)AncTypeSecondary.Standard.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryStdOutShitaPriType", AncTypeSecondary.Standard.Outside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondaryStdOutShitaPriL1", AncTypeSecondary.Standard.Outside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondaryStdOutShitaPriL2", AncTypeSecondary.Standard.Outside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondaryStdOutShitaPriL3", AncTypeSecondary.Standard.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondaryStdOutShitaPriLa", AncTypeSecondary.Standard.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondaryStdOutShitaPriNige", AncTypeSecondary.Standard.Outside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondaryStdOutShitaPriNigeType", (int)AncTypeSecondary.Standard.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryStdOutShitaSecType", AncTypeSecondary.Standard.Outside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondaryStdOutShitaSecL1", AncTypeSecondary.Standard.Outside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondaryStdOutShitaSecL2", AncTypeSecondary.Standard.Outside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondaryStdOutShitaSecL3", AncTypeSecondary.Standard.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondaryStdOutShitaSecLa", AncTypeSecondary.Standard.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondaryStdOutShitaSecNige", AncTypeSecondary.Standard.Outside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryStdOutShitaSecNigeType", (int)AncTypeSecondary.Standard.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryStdInUwaPriType", AncTypeSecondary.Standard.Inside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondaryStdInUwaPriL1", AncTypeSecondary.Standard.Inside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondaryStdInUwaPriL2", AncTypeSecondary.Standard.Inside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondaryStdInUwaPriL3", AncTypeSecondary.Standard.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondaryStdInUwaPriLa", AncTypeSecondary.Standard.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondaryStdInUwaPriNige", AncTypeSecondary.Standard.Inside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondaryStdInUwaPriNigeType", (int)AncTypeSecondary.Standard.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryStdInUwaSecType", AncTypeSecondary.Standard.Inside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondaryStdInUwaSecL1", AncTypeSecondary.Standard.Inside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondaryStdInUwaSecL2", AncTypeSecondary.Standard.Inside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondaryStdInUwaSecL3", AncTypeSecondary.Standard.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondaryStdInUwaSecLa", AncTypeSecondary.Standard.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondaryStdInUwaSecNige", AncTypeSecondary.Standard.Inside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryStdInUwaSecNigeType", (int)AncTypeSecondary.Standard.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryStdInShitaPriType", AncTypeSecondary.Standard.Inside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondaryStdInShitaPriL1", AncTypeSecondary.Standard.Inside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondaryStdInShitaPriL2", AncTypeSecondary.Standard.Inside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondaryStdInShitaPriL3", AncTypeSecondary.Standard.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondaryStdInShitaPriLa", AncTypeSecondary.Standard.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondaryStdInShitaPriNige", AncTypeSecondary.Standard.Inside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondaryStdInShitaPriNigeType", (int)AncTypeSecondary.Standard.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryStdInShitaSecType", AncTypeSecondary.Standard.Inside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondaryStdInShitaSecL1", AncTypeSecondary.Standard.Inside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondaryStdInShitaSecL2", AncTypeSecondary.Standard.Inside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondaryStdInShitaSecL3", AncTypeSecondary.Standard.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondaryStdInShitaSecLa", AncTypeSecondary.Standard.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondaryStdInShitaSecNige", AncTypeSecondary.Standard.Inside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryStdInShitaSecNigeType", (int)AncTypeSecondary.Standard.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();

			//最上階
			DW.dWrite("AncSecondaryHiOutUwaPriType", AncTypeSecondary.Hight.Outside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondaryHiOutUwaPriL1", AncTypeSecondary.Hight.Outside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondaryHiOutUwaPriL2", AncTypeSecondary.Hight.Outside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondaryHiOutUwaPriL3", AncTypeSecondary.Hight.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondaryHiOutUwaPriLa", AncTypeSecondary.Hight.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondaryHiOutUwaPriNige", AncTypeSecondary.Hight.Outside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondaryHiOutUwaPriNigeType", (int)AncTypeSecondary.Hight.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryHiOutUwaSecType", AncTypeSecondary.Hight.Outside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondaryHiOutUwaSecL1", AncTypeSecondary.Hight.Outside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondaryHiOutUwaSecL2", AncTypeSecondary.Hight.Outside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondaryHiOutUwaSecL3", AncTypeSecondary.Hight.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondaryHiOutUwaSecLa", AncTypeSecondary.Hight.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondaryHiOutUwaSecNige", AncTypeSecondary.Hight.Outside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryHiOutUwaSecNigeType", (int)AncTypeSecondary.Hight.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryHiOutShitaPriType", AncTypeSecondary.Hight.Outside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondaryHiOutShitaPriL1", AncTypeSecondary.Hight.Outside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondaryHiOutShitaPriL2", AncTypeSecondary.Hight.Outside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondaryHiOutShitaPriL3", AncTypeSecondary.Hight.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondaryHiOutShitaPriLa", AncTypeSecondary.Hight.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondaryHiOutShitaPriNige", AncTypeSecondary.Hight.Outside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondaryHiOutShitaPriNigeType", (int)AncTypeSecondary.Hight.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryHiOutShitaSecType", AncTypeSecondary.Hight.Outside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondaryHiOutShitaSecL1", AncTypeSecondary.Hight.Outside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondaryHiOutShitaSecL2", AncTypeSecondary.Hight.Outside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondaryHiOutShitaSecL3", AncTypeSecondary.Hight.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondaryHiOutShitaSecLa", AncTypeSecondary.Hight.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondaryHiOutShitaSecNige", AncTypeSecondary.Hight.Outside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryHiOutShitaSecNigeType", (int)AncTypeSecondary.Hight.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryHiInUwaPriType", AncTypeSecondary.Hight.Inside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondaryHiInUwaPriL1", AncTypeSecondary.Hight.Inside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondaryHiInUwaPriL2", AncTypeSecondary.Hight.Inside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondaryHiInUwaPriL3", AncTypeSecondary.Hight.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondaryHiInUwaPriLa", AncTypeSecondary.Hight.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondaryHiInUwaPriNige", AncTypeSecondary.Hight.Inside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondaryHiInUwaPriNigeType", (int)AncTypeSecondary.Hight.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryHiInUwaSecType", AncTypeSecondary.Hight.Inside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondaryHiInUwaSecL1", AncTypeSecondary.Hight.Inside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondaryHiInUwaSecL2", AncTypeSecondary.Hight.Inside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondaryHiInUwaSecL3", AncTypeSecondary.Hight.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondaryHiInUwaSecLa", AncTypeSecondary.Hight.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondaryHiInUwaSecNige", AncTypeSecondary.Hight.Inside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryHiInUwaSecNigeType", (int)AncTypeSecondary.Hight.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryHiInShitaPriType", AncTypeSecondary.Hight.Inside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondaryHiInShitaPriL1", AncTypeSecondary.Hight.Inside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondaryHiInShitaPriL2", AncTypeSecondary.Hight.Inside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondaryHiInShitaPriL3", AncTypeSecondary.Hight.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondaryHiInShitaPriLa", AncTypeSecondary.Hight.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondaryHiInShitaPriNige", AncTypeSecondary.Hight.Inside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondaryHiInShitaPriNigeType", (int)AncTypeSecondary.Hight.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryHiInShitaSecType", AncTypeSecondary.Hight.Inside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondaryHiInShitaSecL1", AncTypeSecondary.Hight.Inside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondaryHiInShitaSecL2", AncTypeSecondary.Hight.Inside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondaryHiInShitaSecL3", AncTypeSecondary.Hight.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondaryHiInShitaSecLa", AncTypeSecondary.Hight.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondaryHiInShitaSecNige", AncTypeSecondary.Hight.Inside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryHiInShitaSecNigeType", (int)AncTypeSecondary.Hight.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();

			DW.dString("-----------------------"); DW.dEnter();
			//基礎小梁
			DW.dWrite("AncSecondaryKBaOutUwaPriType", AncTypeSecondary.KobariBase.Outside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondaryKBaOutUwaPriL1", AncTypeSecondary.KobariBase.Outside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondaryKBaOutUwaPriL2", AncTypeSecondary.KobariBase.Outside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondaryKBaOutUwaPriL3", AncTypeSecondary.KobariBase.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondaryKBaOutUwaPriLa", AncTypeSecondary.KobariBase.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondaryKBaOutUwaPriNige", AncTypeSecondary.KobariBase.Outside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondaryKBaOutUwaPriNigeType", (int)AncTypeSecondary.KobariBase.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKBaOutUwaSecType", AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondaryKBaOutUwaSecL1", AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondaryKBaOutUwaSecL2", AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondaryKBaOutUwaSecL3", AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondaryKBaOutUwaSecLa", AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondaryKBaOutUwaSecNige", AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryKBaOutUwaSecNigeType", (int)AncTypeSecondary.KobariBase.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKBaOutShitaPriType", AncTypeSecondary.KobariBase.Outside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondaryKBaOutShitaPriL1", AncTypeSecondary.KobariBase.Outside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondaryKBaOutShitaPriL2", AncTypeSecondary.KobariBase.Outside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondaryKBaOutShitaPriL3", AncTypeSecondary.KobariBase.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondaryKBaOutShitaPriLa", AncTypeSecondary.KobariBase.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondaryKBaOutShitaPriNige", AncTypeSecondary.KobariBase.Outside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondaryKBaOutShitaPriNigeType", (int)AncTypeSecondary.KobariBase.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKBaOutShitaSecType", AncTypeSecondary.KobariBase.Outside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondaryKBaOutShitaSecL1", AncTypeSecondary.KobariBase.Outside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondaryKBaOutShitaSecL2", AncTypeSecondary.KobariBase.Outside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondaryKBaOutShitaSecL3", AncTypeSecondary.KobariBase.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondaryKBaOutShitaSecLa", AncTypeSecondary.KobariBase.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondaryKBaOutShitaSecNige", AncTypeSecondary.KobariBase.Outside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryKBaOutShitaSecNigeType", (int)AncTypeSecondary.KobariBase.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKBaInUwaPriType", AncTypeSecondary.KobariBase.Inside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondaryKBaInUwaPriL1", AncTypeSecondary.KobariBase.Inside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondaryKBaInUwaPriL2", AncTypeSecondary.KobariBase.Inside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondaryKBaInUwaPriL3", AncTypeSecondary.KobariBase.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondaryKBaInUwaPriLa", AncTypeSecondary.KobariBase.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondaryKBaInUwaPriNige", AncTypeSecondary.KobariBase.Inside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondaryKBaInUwaPriNigeType", (int)AncTypeSecondary.KobariBase.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKBaInUwaSecType", AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondaryKBaInUwaSecL1", AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondaryKBaInUwaSecL2", AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondaryKBaInUwaSecL3", AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondaryKBaInUwaSecLa", AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondaryKBaInUwaSecNige", AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryKBaInUwaSecNigeType", (int)AncTypeSecondary.KobariBase.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKBaInShitaPriType", AncTypeSecondary.KobariBase.Inside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondaryKBaInShitaPriL1", AncTypeSecondary.KobariBase.Inside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondaryKBaInShitaPriL2", AncTypeSecondary.KobariBase.Inside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondaryKBaInShitaPriL3", AncTypeSecondary.KobariBase.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondaryKBaInShitaPriLa", AncTypeSecondary.KobariBase.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondaryKBaInShitaPriNige", AncTypeSecondary.KobariBase.Inside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondaryKBaInShitaPriNigeType", (int)AncTypeSecondary.KobariBase.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKBaInShitaSecType", AncTypeSecondary.KobariBase.Inside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondaryKBaInShitaSecL1", AncTypeSecondary.KobariBase.Inside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondaryKBaInShitaSecL2", AncTypeSecondary.KobariBase.Inside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondaryKBaInShitaSecL3", AncTypeSecondary.KobariBase.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondaryKBaInShitaSecLa", AncTypeSecondary.KobariBase.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondaryKBaInShitaSecNige", AncTypeSecondary.KobariBase.Inside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryKBaInShitaSecNigeType", (int)AncTypeSecondary.KobariBase.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();

			//一般階小梁
			DW.dWrite("AncSecondaryKStdOutUwaPriType", AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondaryKStdOutUwaPriL1", AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondaryKStdOutUwaPriL2", AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondaryKStdOutUwaPriL3", AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondaryKStdOutUwaPriLa", AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondaryKStdOutUwaPriNige", AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondaryKStdOutUwaPriNigeType", (int)AncTypeSecondary.KobariStandard.Outside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKStdOutUwaSecType", AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondaryKStdOutUwaSecL1", AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondaryKStdOutUwaSecL2", AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondaryKStdOutUwaSecL3", AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondaryKStdOutUwaSecLa", AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondaryKStdOutUwaSecNige", AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryKStdOutUwaSecNigeType", (int)AncTypeSecondary.KobariStandard.Outside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKStdOutShitaPriType", AncTypeSecondary.KobariStandard.Outside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondaryKStdOutShitaPriL1", AncTypeSecondary.KobariStandard.Outside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondaryKStdOutShitaPriL2", AncTypeSecondary.KobariStandard.Outside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondaryKStdOutShitaPriL3", AncTypeSecondary.KobariStandard.Outside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondaryKStdOutShitaPriLa", AncTypeSecondary.KobariStandard.Outside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondaryKStdOutShitaPriNige", AncTypeSecondary.KobariStandard.Outside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondaryKStdOutShitaPriNigeType", (int)AncTypeSecondary.KobariStandard.Outside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKStdOutShitaSecType", AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondaryKStdOutShitaSecL1", AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondaryKStdOutShitaSecL2", AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondaryKStdOutShitaSecL3", AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondaryKStdOutShitaSecLa", AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondaryKStdOutShitaSecNige", AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryKStdOutShitaSecNigeType", (int)AncTypeSecondary.KobariStandard.Outside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKStdInUwaPriType", AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.type, 5);
			DW.dWrite("AncSecondaryKStdInUwaPriL1", AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.L1, 5);
			DW.dWrite("AncSecondaryKStdInUwaPriL2", AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.L2, 5);
			DW.dWrite("AncSecondaryKStdInUwaPriL3", AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.L3, 5);
			DW.dWrite("AncSecondaryKStdInUwaPriLa", AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.La, 5);
			DW.dWrite("AncSecondaryKStdInUwaPriNige", AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.Nige, 5);
			DW.dWrite("AncSecondaryKStdInUwaPriNigeType", (int)AncTypeSecondary.KobariStandard.Inside.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKStdInUwaSecType", AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.type, 5);
			DW.dWrite("AncSecondaryKStdInUwaSecL1", AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.L1, 5);
			DW.dWrite("AncSecondaryKStdInUwaSecL2", AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.L2, 5);
			DW.dWrite("AncSecondaryKStdInUwaSecL3", AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.L3, 5);
			DW.dWrite("AncSecondaryKStdInUwaSecLa", AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.La, 5);
			DW.dWrite("AncSecondaryKStdInUwaSecNige", AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryKStdInUwaSecNigeType", (int)AncTypeSecondary.KobariStandard.Inside.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKStdInShitaPriType", AncTypeSecondary.KobariStandard.Inside.Shita.Primary.type, 5);
			DW.dWrite("AncSecondaryKStdInShitaPriL1", AncTypeSecondary.KobariStandard.Inside.Shita.Primary.L1, 5);
			DW.dWrite("AncSecondaryKStdInShitaPriL2", AncTypeSecondary.KobariStandard.Inside.Shita.Primary.L2, 5);
			DW.dWrite("AncSecondaryKStdInShitaPriL3", AncTypeSecondary.KobariStandard.Inside.Shita.Primary.L3, 5);
			DW.dWrite("AncSecondaryKStdInShitaPriLa", AncTypeSecondary.KobariStandard.Inside.Shita.Primary.La, 5);
			DW.dWrite("AncSecondaryKStdInShitaPriNige", AncTypeSecondary.KobariStandard.Inside.Shita.Primary.Nige, 5);
			DW.dWrite("AncSecondaryKStdInShitaPriNigeType", (int)AncTypeSecondary.KobariStandard.Inside.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("AncSecondaryKStdInShitaSecType", AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.type, 5);
			DW.dWrite("AncSecondaryKStdInShitaSecL1", AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.L1, 5);
			DW.dWrite("AncSecondaryKStdInShitaSecL2", AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.L2, 5);
			DW.dWrite("AncSecondaryKStdInShitaSecL3", AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.L3, 5);
			DW.dWrite("AncSecondaryKStdInShitaSecLa", AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.La, 5);
			DW.dWrite("AncSecondaryKStdInShitaSecNige", AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.Nige, 5);
			DW.dWrite("AncSecondaryKStdInShitaSecNigeType", (int)AncTypeSecondary.KobariStandard.Inside.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			#endregion

			#region 余長

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//余長タイプ
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			//基礎大梁
			DW.dWrite("YoBaOutUwaSidLPos", (int)YotyouType.Base.Outside.Uwa.Side.Lo_pos, 5);
			DW.dWrite("YoBaOutUwaSidLDPos", YotyouType.Base.Outside.Uwa.Side.dPosition, 5);
			DW.dWrite("YoBaOutUwaSidYotyou", YotyouType.Base.Outside.Uwa.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoBaOutUwaCenLPos", (int)YotyouType.Base.Outside.Uwa.Center.Lo_pos, 5);
			DW.dWrite("YoBaOutUwaCenLDPos", YotyouType.Base.Outside.Uwa.Center.dPosition, 5);
			DW.dWrite("YoBaOutUwaCenYotyou", YotyouType.Base.Outside.Uwa.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoBaOutShitaSidLPos", (int)YotyouType.Base.Outside.Shita.Side.Lo_pos, 5);
			DW.dWrite("YoBaOutShitaSidLDPos", YotyouType.Base.Outside.Shita.Side.dPosition, 5);
			DW.dWrite("YoBaOutShitaSidYotyou", YotyouType.Base.Outside.Shita.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoBaOutShitaCenLPos", (int)YotyouType.Base.Outside.Shita.Center.Lo_pos, 5);
			DW.dWrite("YoBaOutShitaCenLDPos", YotyouType.Base.Outside.Shita.Center.dPosition, 5);
			DW.dWrite("YoBaOutShitaCenYotyou", YotyouType.Base.Outside.Shita.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoBaInUwaSidLPos", (int)YotyouType.Base.Inside.Uwa.Side.Lo_pos, 5);
			DW.dWrite("YoBaInUwaSidLDPos", YotyouType.Base.Inside.Uwa.Side.dPosition, 5);
			DW.dWrite("YoBaInUwaSidYotyou", YotyouType.Base.Inside.Uwa.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoBaInUwaCenLPos", (int)YotyouType.Base.Inside.Uwa.Center.Lo_pos, 5);
			DW.dWrite("YoBaInUwaCenLDPos", YotyouType.Base.Inside.Uwa.Center.dPosition, 5);
			DW.dWrite("YoBaInUwaCenYotyou", YotyouType.Base.Inside.Uwa.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoBaInShitaSidLPos", (int)YotyouType.Base.Inside.Shita.Side.Lo_pos, 5);
			DW.dWrite("YoBaInShitaSidLDPos", YotyouType.Base.Inside.Shita.Side.dPosition, 5);
			DW.dWrite("YoBaInShitaSidYotyou", YotyouType.Base.Inside.Shita.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoBaInShitaCenLPos", (int)YotyouType.Base.Inside.Shita.Center.Lo_pos, 5);
			DW.dWrite("YoBaInShitaCenLDPos", YotyouType.Base.Inside.Shita.Center.dPosition, 5);
			DW.dWrite("YoBaInShitaCenYotyou", YotyouType.Base.Inside.Shita.Center.yotyou, 5);
			DW.dEnter();

			//一般階大梁
			DW.dWrite("YoStdOutUwaSidLPos", (int)YotyouType.Standard.Outside.Uwa.Side.Lo_pos, 5);
			DW.dWrite("YoStdOutUwaSidLDPos", YotyouType.Standard.Outside.Uwa.Side.dPosition, 5);
			DW.dWrite("YoStdOutUwaSidYotyou", YotyouType.Standard.Outside.Uwa.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoStdOutUwaCenLPos", (int)YotyouType.Standard.Outside.Uwa.Center.Lo_pos, 5);
			DW.dWrite("YoStdOutUwaCenLDPos", YotyouType.Standard.Outside.Uwa.Center.dPosition, 5);
			DW.dWrite("YoStdOutUwaCenYotyou", YotyouType.Standard.Outside.Uwa.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoStdOutShitaSidLPos", (int)YotyouType.Standard.Outside.Shita.Side.Lo_pos, 5);
			DW.dWrite("YoStdOutShitaSidLDPos", YotyouType.Standard.Outside.Shita.Side.dPosition, 5);
			DW.dWrite("YoStdOutShitaSidYotyou", YotyouType.Standard.Outside.Shita.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoStdOutShitaCenLPos", (int)YotyouType.Standard.Outside.Shita.Center.Lo_pos, 5);
			DW.dWrite("YoStdOutShitaCenLDPos", YotyouType.Standard.Outside.Shita.Center.dPosition, 5);
			DW.dWrite("YoStdOutShitaCenYotyou", YotyouType.Standard.Outside.Shita.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoStdInUwaSidLPos", (int)YotyouType.Standard.Inside.Uwa.Side.Lo_pos, 5);
			DW.dWrite("YoStdInUwaSidLDPos", YotyouType.Standard.Inside.Uwa.Side.dPosition, 5);
			DW.dWrite("YoStdInUwaSidYotyou", YotyouType.Standard.Inside.Uwa.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoStdInUwaCenLPos", (int)YotyouType.Standard.Inside.Uwa.Center.Lo_pos, 5);
			DW.dWrite("YoStdInUwaCenLDPos", YotyouType.Standard.Inside.Uwa.Center.dPosition, 5);
			DW.dWrite("YoStdInUwaCenYotyou", YotyouType.Standard.Inside.Uwa.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoStdInShitaSidLPos", (int)YotyouType.Standard.Inside.Shita.Side.Lo_pos, 5);
			DW.dWrite("YoStdInShitaSidLDPos", YotyouType.Standard.Inside.Shita.Side.dPosition, 5);
			DW.dWrite("YoStdInShitaSidYotyou", YotyouType.Standard.Inside.Shita.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoStdInShitaCenLPos", (int)YotyouType.Standard.Inside.Shita.Center.Lo_pos, 5);
			DW.dWrite("YoStdInShitaCenLDPos", YotyouType.Standard.Inside.Shita.Center.dPosition, 5);
			DW.dWrite("YoStdInShitaCenYotyou", YotyouType.Standard.Inside.Shita.Center.yotyou, 5);
			DW.dEnter();

			DW.dString("-----------------------"); DW.dEnter();

			//基礎小梁
			DW.dWrite("YoKBaOutUwaSidLPos", (int)YotyouType.KobariBase.Outside.Uwa.Side.Lo_pos, 5);
			DW.dWrite("YoKBaOutUwaSidLDPos", YotyouType.KobariBase.Outside.Uwa.Side.dPosition, 5);
			DW.dWrite("YoKBaOutUwaSidYotyou", YotyouType.KobariBase.Outside.Uwa.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKBaOutUwaCenLPos", (int)YotyouType.KobariBase.Outside.Uwa.Center.Lo_pos, 5);
			DW.dWrite("YoKBaOutUwaCenLDPos", YotyouType.KobariBase.Outside.Uwa.Center.dPosition, 5);
			DW.dWrite("YoKBaOutUwaCenYotyou", YotyouType.KobariBase.Outside.Uwa.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKBaOutShitaSidLPos", (int)YotyouType.KobariBase.Outside.Shita.Side.Lo_pos, 5);
			DW.dWrite("YoKBaOutShitaSidLDPos", YotyouType.KobariBase.Outside.Shita.Side.dPosition, 5);
			DW.dWrite("YoKBaOutShitaSidYotyou", YotyouType.KobariBase.Outside.Shita.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKBaOutShitaCenLPos", (int)YotyouType.KobariBase.Outside.Shita.Center.Lo_pos, 5);
			DW.dWrite("YoKBaOutShitaCenLDPos", YotyouType.KobariBase.Outside.Shita.Center.dPosition, 5);
			DW.dWrite("YoKBaOutShitaCenYotyou", YotyouType.KobariBase.Outside.Shita.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKBaInUwaSidLPos", (int)YotyouType.KobariBase.Inside.Uwa.Side.Lo_pos, 5);
			DW.dWrite("YoKBaInUwaSidLDPos", YotyouType.KobariBase.Inside.Uwa.Side.dPosition, 5);
			DW.dWrite("YoKBaInUwaSidYotyou", YotyouType.KobariBase.Inside.Uwa.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKBaInUwaCenLPos", (int)YotyouType.KobariBase.Inside.Uwa.Center.Lo_pos, 5);
			DW.dWrite("YoKBaInUwaCenLDPos", YotyouType.KobariBase.Inside.Uwa.Center.dPosition, 5);
			DW.dWrite("YoKBaInUwaCenYotyou", YotyouType.KobariBase.Inside.Uwa.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKBaInShitaSidLPos", (int)YotyouType.KobariBase.Inside.Shita.Side.Lo_pos, 5);
			DW.dWrite("YoKBaInShitaSidLDPos", YotyouType.KobariBase.Inside.Shita.Side.dPosition, 5);
			DW.dWrite("YoKBaInShitaSidYotyou", YotyouType.KobariBase.Inside.Shita.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKBaInShitaCenLPos", (int)YotyouType.KobariBase.Inside.Shita.Center.Lo_pos, 5);
			DW.dWrite("YoKBaInShitaCenLDPos", YotyouType.KobariBase.Inside.Shita.Center.dPosition, 5);
			DW.dWrite("YoKBaInShitaCenYotyou", YotyouType.KobariBase.Inside.Shita.Center.yotyou, 5);
			DW.dEnter();

			//一般階小梁
			DW.dWrite("YoKStdOutUwaSidLPos", (int)YotyouType.KobariStandard.Outside.Uwa.Side.Lo_pos, 5);
			DW.dWrite("YoKStdOutUwaSidLDPos", YotyouType.KobariStandard.Outside.Uwa.Side.dPosition, 5);
			DW.dWrite("YoKStdOutUwaSidYotyou", YotyouType.KobariStandard.Outside.Uwa.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKStdOutUwaCenLPos", (int)YotyouType.KobariStandard.Outside.Uwa.Center.Lo_pos, 5);
			DW.dWrite("YoKStdOutUwaCenLDPos", YotyouType.KobariStandard.Outside.Uwa.Center.dPosition, 5);
			DW.dWrite("YoKStdOutUwaCenYotyou", YotyouType.KobariStandard.Outside.Uwa.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKStdOutShitaSidLPos", (int)YotyouType.KobariStandard.Outside.Shita.Side.Lo_pos, 5);
			DW.dWrite("YoKStdOutShitaSidLDPos", YotyouType.KobariStandard.Outside.Shita.Side.dPosition, 5);
			DW.dWrite("YoKStdOutShitaSidYotyou", YotyouType.KobariStandard.Outside.Shita.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKStdOutShitaCenLPos", (int)YotyouType.KobariStandard.Outside.Shita.Center.Lo_pos, 5);
			DW.dWrite("YoKStdOutShitaCenLDPos", YotyouType.KobariStandard.Outside.Shita.Center.dPosition, 5);
			DW.dWrite("YoKStdOutShitaCenYotyou", YotyouType.KobariStandard.Outside.Shita.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKStdInUwaSidLPos", (int)YotyouType.KobariStandard.Inside.Uwa.Side.Lo_pos, 5);
			DW.dWrite("YoKStdInUwaSidLDPos", YotyouType.KobariStandard.Inside.Uwa.Side.dPosition, 5);
			DW.dWrite("YoKStdInUwaSidYotyou", YotyouType.KobariStandard.Inside.Uwa.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKStdInUwaCenLPos", (int)YotyouType.KobariStandard.Inside.Uwa.Center.Lo_pos, 5);
			DW.dWrite("YoKStdInUwaCenLDPos", YotyouType.KobariStandard.Inside.Uwa.Center.dPosition, 5);
			DW.dWrite("YoKStdInUwaCenYotyou", YotyouType.KobariStandard.Inside.Uwa.Center.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKStdInShitaSidLPos", (int)YotyouType.KobariStandard.Inside.Shita.Side.Lo_pos, 5);
			DW.dWrite("YoKStdInShitaSidLDPos", YotyouType.KobariStandard.Inside.Shita.Side.dPosition, 5);
			DW.dWrite("YoKStdInShitaSidYotyou", YotyouType.KobariStandard.Inside.Shita.Side.yotyou, 5);
			DW.dEnter();
			DW.dWrite("YoKStdInShitaCenLPos", (int)YotyouType.KobariStandard.Inside.Shita.Center.Lo_pos, 5);
			DW.dWrite("YoKStdInShitaCenLDPos", YotyouType.KobariStandard.Inside.Shita.Center.dPosition, 5);
			DW.dWrite("YoKStdInShitaCenYotyou", YotyouType.KobariStandard.Inside.Shita.Center.yotyou, 5);
			DW.dEnter();

			#endregion

			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("LoNormalGirder", LoNormalGirder, 3);
			DW.dWrite("LoNormalBeam", LoNormalBeam, 3);
			DW.dWrite("LoFoundationGirder", LoFoundationGirder, 3);
			DW.dWrite("LoFoundationBeam", LoFoundationBeam, 3);
			DW.dEnter();

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//ハンチの余長
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("HanchiTeityakuToIn",HanchiTeityaku.toIn,5);
			DW.dWrite("HanchiTeityakuToOut",HanchiTeityaku.toOut,5);
			DW.dEnter();

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//キャンティの定着・余長

			#region Primary
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("CantyTeiStdUwaPriType",Canty.Teityaku.Standard.Uwa.Primary.type,5);
			DW.dWrite("CantyTeiStdUwaPriL1",Canty.Teityaku.Standard.Uwa.Primary.L1,5);
			DW.dWrite("CantyTeiStdUwaPriL2",Canty.Teityaku.Standard.Uwa.Primary.L2,5);
			DW.dWrite("CantyTeiStdUwaPriL3", Canty.Teityaku.Standard.Uwa.Primary.L3, 5);
			DW.dWrite("CantyTeiStdUwaPriLa", Canty.Teityaku.Standard.Uwa.Primary.La, 5);
			DW.dWrite("CantyTeiStdUwaPriNige",Canty.Teityaku.Standard.Uwa.Primary.Nige,5);
			DW.dWrite("CantyTeiStdUwaPriNigeType", (int)Canty.Teityaku.Standard.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantyTeiStdUwaSecType",Canty.Teityaku.Standard.Uwa.Secondary.type,5);
			DW.dWrite("CantyTeiStdUwaSecL1",Canty.Teityaku.Standard.Uwa.Secondary.L1,5);
			DW.dWrite("CantyTeiStdUwaSecL2",Canty.Teityaku.Standard.Uwa.Secondary.L2,5);
			DW.dWrite("CantyTeiStdUwaSecL3", Canty.Teityaku.Standard.Uwa.Secondary.L3, 5);
			DW.dWrite("CantyTeiStdUwaSecLa", Canty.Teityaku.Standard.Uwa.Secondary.La, 5);
			DW.dWrite("CantyTeiStdUwaSecNige", Canty.Teityaku.Standard.Uwa.Secondary.Nige, 5);
			DW.dWrite("CantyTeiStdUwaSecNigeType", (int)Canty.Teityaku.Standard.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantyTeiStdShitaPriType",Canty.Teityaku.Standard.Shita.Primary.type,5);
			DW.dWrite("CantyTeiStdShitaPriL1",Canty.Teityaku.Standard.Shita.Primary.L1,5);
			DW.dWrite("CantyTeiStdShitaPriL2",Canty.Teityaku.Standard.Shita.Primary.L2,5);
			DW.dWrite("CantyTeiStdShitaPriL3", Canty.Teityaku.Standard.Shita.Primary.L3, 5);
			DW.dWrite("CantyTeiStdShitaPriLa", Canty.Teityaku.Standard.Shita.Primary.La, 5);
			DW.dWrite("CantyTeiStdShitaPriNige", Canty.Teityaku.Standard.Shita.Primary.Nige, 5);
			DW.dWrite("CantyTeiStdShitaPriNigeType", (int)Canty.Teityaku.Standard.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantyTeiStdShitaSecType",Canty.Teityaku.Standard.Shita.Secondary.type,5);
			DW.dWrite("CantyTeiStdShitaSecL1",Canty.Teityaku.Standard.Shita.Secondary.L1,5);
			DW.dWrite("CantyTeiStdShitaSecL2",Canty.Teityaku.Standard.Shita.Secondary.L2,5);
			DW.dWrite("CantyTeiStdShitaSecL3", Canty.Teityaku.Standard.Shita.Secondary.L3, 5);
			DW.dWrite("CantyTeiStdShitaSecLa", Canty.Teityaku.Standard.Shita.Secondary.La, 5);
			DW.dWrite("CantyTeiStdShitaSecNige", Canty.Teityaku.Standard.Shita.Secondary.Nige, 5);
			DW.dWrite("CantyTeiStdShitaSecNigeType", (int)Canty.Teityaku.Standard.Shita.Secondary.NigeType, 5);
			DW.dEnter();

			DW.dWrite("CantyTeiBaUwaPriType",Canty.Teityaku.Base.Uwa.Primary.type,5);
			DW.dWrite("CantyTeiBaUwaPriL1",Canty.Teityaku.Base.Uwa.Primary.L1,5);
			DW.dWrite("CantyTeiBaUwaPriL2",Canty.Teityaku.Base.Uwa.Primary.L2,5);
			DW.dWrite("CantyTeiBaUwaPriL3", Canty.Teityaku.Base.Uwa.Primary.L3, 5);
			DW.dWrite("CantyTeiBaUwaPriLa", Canty.Teityaku.Base.Uwa.Primary.La, 5);
			DW.dWrite("CantyTeiBaUwaPriNige", Canty.Teityaku.Base.Uwa.Primary.Nige, 5);
			DW.dWrite("CantyTeiBaUwaPriNigeType", (int)Canty.Teityaku.Base.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantyTeiBaUwaSecType",Canty.Teityaku.Base.Uwa.Secondary.type,5);
			DW.dWrite("CantyTeiBaUwaSecL1",Canty.Teityaku.Base.Uwa.Secondary.L1,5);
			DW.dWrite("CantyTeiBaUwaSecL2",Canty.Teityaku.Base.Uwa.Secondary.L2,5);
			DW.dWrite("CantyTeiBaUwaSecL3", Canty.Teityaku.Base.Uwa.Secondary.L3, 5);
			DW.dWrite("CantyTeiBaUwaSecLa", Canty.Teityaku.Base.Uwa.Secondary.La, 5);
			DW.dWrite("CantyTeiBaUwaSecNige", Canty.Teityaku.Base.Uwa.Secondary.Nige, 5);
			DW.dWrite("CantyTeiBaUwaSecNigeType", (int)Canty.Teityaku.Base.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantyTeiBaShitaPriType",Canty.Teityaku.Base.Shita.Primary.type,5);
			DW.dWrite("CantyTeiBaShitaPriL1",Canty.Teityaku.Base.Shita.Primary.L1,5);
			DW.dWrite("CantyTeiBaShitaPriL2",Canty.Teityaku.Base.Shita.Primary.L2,5);
			DW.dWrite("CantyTeiBaShitaPriL3", Canty.Teityaku.Base.Shita.Primary.L3, 5);
			DW.dWrite("CantyTeiBaShitaPriLa", Canty.Teityaku.Base.Shita.Primary.La, 5);
			DW.dWrite("CantyTeiBaShitaPriNige", Canty.Teityaku.Base.Shita.Primary.Nige, 5);
			DW.dWrite("CantyTeiBaShitaPriNigeType", (int)Canty.Teityaku.Base.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantyTeiBaShitaSecType",Canty.Teityaku.Base.Shita.Secondary.type,5);
			DW.dWrite("CantyTeiBaShitaSecL1",Canty.Teityaku.Base.Shita.Secondary.L1,5);
			DW.dWrite("CantyTeiBaShitaSecL2",Canty.Teityaku.Base.Shita.Secondary.L2,5);
			DW.dWrite("CantyTeiBaShitaSecL3", Canty.Teityaku.Base.Shita.Secondary.L3, 5);
			DW.dWrite("CantyTeiBaShitaSecLa", Canty.Teityaku.Base.Shita.Secondary.La, 5);
			DW.dWrite("CantyTeiBaShitaSecNige", Canty.Teityaku.Base.Shita.Secondary.Nige, 5);
			DW.dWrite("CantyTeiBaShitaSecNigeType", (int)Canty.Teityaku.Base.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			#endregion

			#region Secondary
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("CantiTeiSecondaryStdUwaPriType", Canty.TeityakuSecondary.Standard.Uwa.Primary.type, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaPriL1", Canty.TeityakuSecondary.Standard.Uwa.Primary.L1, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaPriL2", Canty.TeityakuSecondary.Standard.Uwa.Primary.L2, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaPriL3", Canty.TeityakuSecondary.Standard.Uwa.Primary.L3, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaPriLa", Canty.TeityakuSecondary.Standard.Uwa.Primary.La, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaPriNige", Canty.TeityakuSecondary.Standard.Uwa.Primary.Nige, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaPriNigeType", (int)Canty.TeityakuSecondary.Standard.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantiTeiSecondaryStdUwaSecType", Canty.TeityakuSecondary.Standard.Uwa.Secondary.type, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaSecL1", Canty.TeityakuSecondary.Standard.Uwa.Secondary.L1, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaSecL2", Canty.TeityakuSecondary.Standard.Uwa.Secondary.L2, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaSecL3", Canty.TeityakuSecondary.Standard.Uwa.Secondary.L3, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaSecLa", Canty.TeityakuSecondary.Standard.Uwa.Secondary.La, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaSecNige", Canty.TeityakuSecondary.Standard.Uwa.Secondary.Nige, 5);
			DW.dWrite("CantiTeiSecondaryStdUwaSecNigeType", (int)Canty.TeityakuSecondary.Standard.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantiTeiSecondaryStdShitaPriType", Canty.TeityakuSecondary.Standard.Shita.Primary.type, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaPriL1", Canty.TeityakuSecondary.Standard.Shita.Primary.L1, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaPriL2", Canty.TeityakuSecondary.Standard.Shita.Primary.L2, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaPriL3", Canty.TeityakuSecondary.Standard.Shita.Primary.L3, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaPriLa", Canty.TeityakuSecondary.Standard.Shita.Primary.La, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaPriNige", Canty.TeityakuSecondary.Standard.Shita.Primary.Nige, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaPriNigeType", (int)Canty.TeityakuSecondary.Standard.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantiTeiSecondaryStdShitaSecType", Canty.TeityakuSecondary.Standard.Shita.Secondary.type, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaSecL1", Canty.TeityakuSecondary.Standard.Shita.Secondary.L1, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaSecL2", Canty.TeityakuSecondary.Standard.Shita.Secondary.L2, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaSecLa", Canty.TeityakuSecondary.Standard.Shita.Secondary.La, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaSecNige", Canty.TeityakuSecondary.Standard.Shita.Secondary.Nige, 5);
			DW.dWrite("CantiTeiSecondaryStdShitaSecNigeType", (int)Canty.TeityakuSecondary.Standard.Shita.Secondary.NigeType, 5);
			DW.dEnter();

			DW.dWrite("CantiTeiSecondaryBaUwaPriType", Canty.TeityakuSecondary.Base.Uwa.Primary.type, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaPriL1", Canty.TeityakuSecondary.Base.Uwa.Primary.L1, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaPriL2", Canty.TeityakuSecondary.Base.Uwa.Primary.L2, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaPriL3", Canty.TeityakuSecondary.Base.Uwa.Primary.L3, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaPriLa", Canty.TeityakuSecondary.Base.Uwa.Primary.La, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaPriNige", Canty.TeityakuSecondary.Base.Uwa.Primary.Nige, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaPriNigeType", (int)Canty.TeityakuSecondary.Base.Uwa.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantiTeiSecondaryBaUwaSecType", Canty.TeityakuSecondary.Base.Uwa.Secondary.type, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaSecL1", Canty.TeityakuSecondary.Base.Uwa.Secondary.L1, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaSecL2", Canty.TeityakuSecondary.Base.Uwa.Secondary.L2, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaSecL3", Canty.TeityakuSecondary.Base.Uwa.Secondary.L3, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaSecLa", Canty.TeityakuSecondary.Base.Uwa.Secondary.La, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaSecNige", Canty.TeityakuSecondary.Base.Uwa.Secondary.Nige, 5);
			DW.dWrite("CantiTeiSecondaryBaUwaSecNigeType", (int)Canty.TeityakuSecondary.Base.Uwa.Secondary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantiTeiSecondaryBaShitaPriType", Canty.TeityakuSecondary.Base.Shita.Primary.type, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaPriL1", Canty.TeityakuSecondary.Base.Shita.Primary.L1, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaPriL2", Canty.TeityakuSecondary.Base.Shita.Primary.L2, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaPriL3", Canty.TeityakuSecondary.Base.Shita.Primary.L3, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaPriLa", Canty.TeityakuSecondary.Base.Shita.Primary.La, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaPriNige", Canty.TeityakuSecondary.Base.Shita.Primary.Nige, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaPriNigeType", (int)Canty.TeityakuSecondary.Base.Shita.Primary.NigeType, 5);
			DW.dEnter();
			DW.dWrite("CantiTeiSecondaryBaShitaSecType", Canty.TeityakuSecondary.Base.Shita.Secondary.type, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaSecL1", Canty.TeityakuSecondary.Base.Shita.Secondary.L1, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaSecL2", Canty.TeityakuSecondary.Base.Shita.Secondary.L2, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaSecL3", Canty.TeityakuSecondary.Base.Shita.Secondary.L3, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaSecLa", Canty.TeityakuSecondary.Base.Shita.Secondary.La, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaSecNige", Canty.TeityakuSecondary.Base.Shita.Secondary.Nige, 5);
			DW.dWrite("CantiTeiSecondaryBaShitaSecNigeType", (int)Canty.TeityakuSecondary.Base.Shita.Secondary.NigeType, 5);
			DW.dEnter();
			#endregion


			DW.dWrite("CantyYotyouLPos", (int)Canty.Yotyou.Lo_pos, 5);
			DW.dWrite("CantyYotyouYotyou", Canty.Yotyou.yotyou, 5);
			DW.dEnter();
			DW.dWrite("CantySentanNige",Canty.Sentan.Nige,5);
			DW.dEnter();
			DW.dWrite("CantyHaraTipType", (int)Canty.HaraTipType, 5);
			DW.dEnter();

			DW.dWrite("DirectStrateAnc",StrateType.Anc,3);
			DW.dWrite("DirectStrateYotyouFromPil",StrateType.YotyouFromPil,3);
			DW.dEnter();

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			// 腹筋の定着・余長
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("HaraTeityakuBaseL1",Hara.Teityaku.Base.L1,5);
			DW.dWrite("HaraTeityakuBaseLength",Hara.Teityaku.Base.Lenght,5);
			DW.dWrite("HaraYotyouBaseType",Hara.Yotyou.Base.type,5);
			DW.dWrite("HaraYotyouBaseYotyou",Hara.Yotyou.Base.yotyou,5);
			DW.dEnter();
			DW.dWrite("HaraTeityakuStandardL1",Hara.Teityaku.Standard.L1,5);
			DW.dWrite("HaraTeityakuStandardLength",Hara.Teityaku.Standard.Lenght,5);
			DW.dWrite("HaraYotyouStandardType",Hara.Yotyou.Standard.type,5);
			DW.dWrite("HaraYotyouStandardYotyou",Hara.Yotyou.Standard.yotyou,5);
			DW.dEnter();
			DW.dWrite("HaraJointMode", (int)Joint.Position.HaraMode, 3);
			DW.dEnter();

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			// キャンティの先端タイプ
			DW.dWrite("CantiTipTypeNormalUpType", (int)Canty.CantiTipsTypeNormal.Up.Type, 3);
			DW.dWrite("CantiTipTypeNormalUpShortLap", Canty.CantiTipsTypeNormal.Up.ShortLapLength, 5);
			DW.dWrite("CantiTipTypeNormalDownType", (int)Canty.CantiTipsTypeNormal.Down.Type, 3);
			DW.dWrite("CantiTipTypeNormalDownShortLap", Canty.CantiTipsTypeNormal.Down.ShortLapLength, 5);
			DW.dEnter();
			DW.dWrite("CantiTipTypeFoundationUpType", (int)Canty.CantiTipsTypeFoundation.Up.Type, 3);
			DW.dWrite("CantiTipTypeFoundationUpShortLap", Canty.CantiTipsTypeFoundation.Up.ShortLapLength, 5);
			DW.dWrite("CantiTipTypeFoundationDownType", (int)Canty.CantiTipsTypeFoundation.Down.Type, 3);
			DW.dWrite("CantiTipTypeFoundationDownShortLap", Canty.CantiTipsTypeFoundation.Down.ShortLapLength, 5);
			DW.dEnter();
			DW.dWrite("CantiTipKaburiNige", Canty.CantiTipKaburiNige, 5);
			DW.dEnter();

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			// リストのサイドタイプ適用ルール
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("NearSideIsCantyRule", ListSideTypeRule.NearSideCanty, 3);
			DW.dEnter();


			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//スターラップ・継手あり
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("StirrupUtitugiJointLen", Stirrup.Utitugi.JointLength, 5);
			DW.dWrite("StirrupUtitugiDansu", Stirrup.Utitugi.Dansu, 5);
			DW.dWrite("StirrupUtitugdistance", Stirrup.Utitugi.Distance, 5);
			DW.dEnter();
			for (int i = 0; i < 10; i++)
			{
				DW.dWrite("count", i, 5);
				DW.dWrite("StirrupUtitugiPositionH", Stirrup.Utitugi.PositionH[i], 5);
				DW.dEnter();
			}
			//DW.dWrite("StirrupUtitugiTaiatsu", Stirrup.Utitugi.Taiatsu, 5);
			//DW.dEnter();
			//-------------------------------------------------------------------------------------------------------------
			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//スターラップのデフォルト形状
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("StirrupStirrup",Stirrup.stirrup,5);
			DW.dWrite("StirrupCaptay",Stirrup.captay,5);
			DW.dEnter();
			DW.dWrite("StirrupNakagoType2",Stirrup.Nakago.type2,5);
			DW.dWrite("StirrupNakagoType3",Stirrup.Nakago.type3,5);
			DW.dWrite("StirrupNakagoType4",Stirrup.Nakago.type4,5);
			DW.dEnter();
			DW.dWrite("StirrupHabadomeType2",Stirrup.Habadome.type2,5);
			DW.dWrite("StirrupHabadomeType3",Stirrup.Habadome.type3,5);
			DW.dWrite("StirrupHabadomeType4",Stirrup.Habadome.type4,5);
			DW.dEnter();
			DW.dWrite("StirrupMeshCapEnable", Stirrup.MeshCap.Enable, 3);
			DW.dWrite("StirrupMeshCapYotyou", Stirrup.MeshCap.Yotyou, 5);
			DW.dEnter();
			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//段差・芯ずれ
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("DansaBase",Dansa.Base,10);
			DW.dWrite("DansaStandard",Dansa.standard,10);
			DW.dWrite("ShinzureBase",Shinzure.Base,10);
			DW.dWrite("ShinzureStandard",Shinzure.standard,10);
			DW.dEnter();
			
			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//まるめ長さ
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("MarumeTeishakuDivide",MarumeLen.TeishakuDivide,5);
			DW.dWrite("MarumeTieshakuLow",MarumeLen.TeishakuLow,5);
			DW.dWrite("MarumeTieshakuUp",MarumeLen.TeishakuUp,5);
			DW.dWrite("MarumeAnc",MarumeLen.Anc,5);
			DW.dWrite("MarumeHatarakiDispMode", MarumeLen.HatarakiDispMode, 3);
			DW.dWrite("MaruleTopYotyouTeishaku",MarumeLen.YotyouTeishaku,3);
			DW.dWrite("MarumeEndRodMarume",MarumeLen.EndRodMarume,3);
			DW.dWrite("MarumeConstMargin", MarumeLen.ConstMargin, 5);
			DW.dEnter();
			
			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//鉄筋種別名称
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("RodStrongKindNameEnable", EnableRodStrongKindName, 3);
			DW.dWrite("RodStrongKindNameMode", (int)RodStrongKindNameMode, 5);
			DW.dEnter();
			DW.dWrite("RorStrongKindNameD",RodStrongKindName.D,5);
			DW.dWrite("RorStrongKindNameS",RodStrongKindName.S,5);
			DW.dWrite("RorStrongKindNameH",RodStrongKindName.H,5);
			DW.dWrite("RorStrongKindNameU",RodStrongKindName.U,5);
			DW.dEnter();
			foreach (RodStrongKindNameExtraBase.DataArray Data in RodStrongKindNameExtra.Data)
			{
				DW.dWrite("RodKind", (int)Data.RodKind, 5);
				DW.dWrite("RodDm", Data.Dm, 5);
				DW.dWrite("RodStrongKindNameExtraName", Data.Name, 10);
				DW.dEnter();
			}

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			// 段取り筋
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			for (int i = 0; i < 4; i++)
			{
				//public enum index { FoundationGir = 0, FoundationBeam = 1, NormalGir = 2, NormalBeam = 3 }
				DW.dWrite("count", i, 3);
				DW.dEnter();
				DW.dWrite("DandoriEnable", Dandori.Dandori_Data[i].Enable, 3);
				DW.dEnter();
				DW.dWrite("DandoriStrong", Dandori.Dandori_Data[i].Strong, 3);
				DW.dWrite("DandoriDm", Dandori.Dandori_Data[i].Dm, 3);
				DW.dEnter();
				DW.dWrite("DandoriLengthDivide", Dandori.Dandori_Data[i].LengthDivide, 3);
				DW.dWrite("DandoriLowNum", Dandori.Dandori_Data[i].LowNum, 3);
				DW.dWrite("DandoriHiNum", Dandori.Dandori_Data[i].HiNum, 3);
				DW.dEnter();
				DW.dWrite("DandoriTeityaku", Dandori.Dandori_Data[i].Teityaku, 5);
				DW.dWrite("DandoriLapLen", Dandori.Dandori_Data[i].LapLen, 5);
				DW.dEnter();
			}

			for (int i = 0; i < 4; i++)
			{
				//public enum index { FoundationGir = 0, FoundationBeam = 1, NormalGir = 2, NormalBeam = 3 }
				DW.dWrite("count", i, 3);
				DW.dEnter();
				DW.dWrite("SlabOsaeEnable", Dandori.SlabOsae_Data[i].Enable, 3);
				DW.dEnter();
				DW.dWrite("SlabOsaeStrong", Dandori.SlabOsae_Data[i].Strong, 3);
				DW.dWrite("SlabOsaeDm", Dandori.SlabOsae_Data[i].Dm, 3);
				DW.dEnter();
				DW.dWrite("SlabOsaeLengthDivide", Dandori.SlabOsae_Data[i].LengthDivide, 3);
				DW.dWrite("SlabOsaeLowNum", Dandori.SlabOsae_Data[i].LowNum, 3);
				DW.dWrite("SlabOsaeHiNum", Dandori.SlabOsae_Data[i].HiNum, 3);
				DW.dEnter();
				DW.dWrite("SlabOsaeTeityaku", Dandori.SlabOsae_Data[i].Teityaku, 5);
				DW.dWrite("SlabOsaeLapLen", Dandori.SlabOsae_Data[i].LapLen, 5);
				DW.dEnter();
			}


			DW.dWrite("DandoriMarumeLenDivide", Dandori.Marume.LengthDivide, 5);
			DW.dWrite("DandoriMarumeLowLen", Dandori.Marume.LowLen, 5);
			DW.dWrite("DandoriMarumeHiLen", Dandori.Marume.HiLen, 5);
			DW.dEnter();
			DW.dWrite("DandoriLimitLen", Dandori.LimitLength, 5);
			DW.dEnter();
			/*
			DW.dWrite("DandoriTsuriageVerticalEnable", Dandori.TsuriageVertical.Enable, 5);
			DW.dWrite("DandoriTsuriageVerticalStrong", Dandori.TsuriageVertical.Strong, 5);
			DW.dWrite("DandoriTsuriageVerticalDm", Dandori.TsuriageVertical.Dm, 5);
			DW.dWrite("DandoriTsuriageVerticalPitch", Dandori.TsuriageVertical.Pitch, 5);
			DW.dEnter();
			*/

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//テーブル・カプラ
			////////////////////////////////////////////////////////////////////////////////////////////////////////
			int str,main,coupler,strong;
			//テーブルの有効
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("AkTableEnable", AkTableEnable == true ? 1 : 0, 3);
			DW.dWrite("bDaboTableWorning", bDaboTableWorning, 5);
			DW.dWrite("bDabuHoujun", bDabuHyoujun, 5);
			DW.dEnter();
			//ダボタイプ
			for(coupler=0;coupler<c.COUPLER_TYPE_MAX;coupler++){
				DW.dWrite("coupler",coupler,3);
				DW.dEnter();
				for(strong=0;strong<4;strong++){
					DW.dWrite("strong",strong,3);
					DW.dEnter();
					for(str=0;str<c.ROD_KIND_MAX;str++){
						DW.dWrite("str",str,3);
						DW.dEnter();
						for(main=0;main<c.ROD_KIND_MAX;main++){
							DW.dWrite("main",main,3);
							DW.dWrite("YoCouplerDaboIndex",CouplerType[coupler].DaboType[strong].DataIndex[str,main],3);
						}
						DW.dEnter();
					}
				}
			}
			DW.dWrite("MachineJointCouplerType",(int)MachineJointCouplerType,3);
			DW.dEnter();

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			//フカシ
			DW.dString("--------------------------------------------------------------------------------"); DW.dEnter();
			DW.dWrite("FukashiTeityakuL1",Fukashi.Teityaku.L1,5);
			DW.dWrite("FukashiTeityakuL2",Fukashi.Teityaku.L2,5);
			DW.dWrite("FukashiTeityakuL3",Fukashi.Teityaku.L3,5);
			DW.dWrite("FukashiTeityakuL4",Fukashi.Teityaku.L4,5);
			DW.dEnter();
			DW.dWrite("FukashiTeityakuNige",Fukashi.Teityaku.Nige,5);
			DW.dWrite("FukashiJointTypeShukin",Fukashi.Joint.ShukinJointType,3);
			DW.dWrite("FukashiJointTypeHara",Fukashi.Joint.HaraJointType,3);
			DW.dWrite("FukashiJointMaxLen",Fukashi.Joint.JointMaxLen,5);
			DW.dEnter();

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			// PC
			DW.dWrite("PC_DefaultBodyType", (int)CPCSpec.DefaultBodyType, 5);
			DW.dWrite("PC_DefaultSpanPCType", (int)CPCSpec.SpanPCType, 5);
			DW.dWrite("PC_DefaultEndPilJoint", (int)CPCSpec.EndPilJoint, 5);
			DW.dEnter();
			DW.dWrite("PC_SidePos_Type", (int)CPCSpec.CSidePosition.PosType, 5);
			DW.dWrite("PC_SidePos_Position", CPCSpec.CSidePosition.position, 5);
			DW.dWrite("PC_CenterPos_Type", (int)CPCSpec.CCenterPosition.AlignType, 5);
			DW.dWrite("PC_CenterPos_JointType", (int)CPCSpec.CCenterPosition.CPCJoint.PosType, 5);
			DW.dWrite("PC_CenterPos_JointPos", CPCSpec.CCenterPosition.CPCJoint.position, 5);
			DW.dEnter();

			////////////////////////////////////////////////////////////////////////////////////////////////////////
			// ネジ・在来
			foreach (var data in CNejiZairai.Datas)
			{
				DW.dWrite("NejiZairaiData", $"{(int)data.Strong}_{data.Dm}_{(int)data.NejiZairai}",10);
			}
			DW.dEnter();


			DW.Close();
			return true;
		}

		#endregion

		#region その他

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 中央部のダボ径を返す
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public int GetDaboInside(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Mage.DaboInside.rod_D[DmIndex];
				case 2: return Mage.DaboInside.rod_S[DmIndex];
				case 3: return Mage.DaboInside.rod_H[DmIndex];
				case 4: return Mage.DaboInside.rod_U[DmIndex];
			}
			return -1;
		}

		// 端部のダボ径を返す
		public int GetDaboTanbu(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Mage.DaboTanbu.rod_D[DmIndex];
				case 2: return Mage.DaboTanbu.rod_S[DmIndex];
				case 3: return Mage.DaboTanbu.rod_H[DmIndex];
				case 4: return Mage.DaboTanbu.rod_U[DmIndex];
			}
			return -1;
		}

		/// <summary>
		/// アンカーの曲げ伸びを返す
		/// </summary>
		/// <param name="DmIndex"></param>
		/// <param name="Strong"></param>
		/// <returns></returns>
		public int GetOEMAnchorNobi(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Mage.OEMAnchorNobi.rod_D[DmIndex];
				case 2: return Mage.OEMAnchorNobi.rod_S[DmIndex];
				case 3: return Mage.OEMAnchorNobi.rod_H[DmIndex];
				case 4: return Mage.OEMAnchorNobi.rod_U[DmIndex];
			}
			return -1;
		}

		/// <summary>
		/// フックの余長を返す
		/// </summary>
		/// <param name="DmIndex"></param>
		/// <param name="Strong"></param>
		/// <returns></returns>
		public int GetOEMHookYotyou(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Mage.OEMHookYotyou.rod_D[DmIndex];
				case 2: return Mage.OEMHookYotyou.rod_S[DmIndex];
				case 3: return Mage.OEMHookYotyou.rod_H[DmIndex];
				case 4: return Mage.OEMHookYotyou.rod_U[DmIndex];
			}
			return -1;
		}


		public int GetTHeadBarHosei(int DmIndex, int StrongType, int AncStart, int AncEnd)
		{
			string stMessage = "Ｔヘッド工法に用意されていない径が使用されました。";
			int JointType = 0; int len = 0;

			switch (StrongType)
			{
				case 1: JointType = Joint.JointKind.rod_D[DmIndex]; break;
				case 2: JointType = Joint.JointKind.rod_S[DmIndex]; break;
				case 3: JointType = Joint.JointKind.rod_H[DmIndex]; break;
				case 4: JointType = Joint.JointKind.rod_U[DmIndex]; break;
			}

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
							throw new Exception(stMessage);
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
								throw new Exception(stMessage);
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
							throw new Exception(stMessage);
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
								throw new Exception(stMessage);
						}
					}
				}
			}
			return len;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 重ね継手長さを返す （径のｎ倍）DmIndex:RodNameListから得られるインデックス Strong: 1:D 2:S 3:H 4:U
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public int GetKasaneLength(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Joint.KasaneNagasa.rod_D[DmIndex];
				case 2: return Joint.KasaneNagasa.rod_S[DmIndex];
				case 3: return Joint.KasaneNagasa.rod_H[DmIndex];
				case 4: return Joint.KasaneNagasa.rod_U[DmIndex];
			}
			return -1;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// フックの折り曲げ余長
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public int GetMage90(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Mage.Mage90.rod_D[DmIndex];
				case 2: return Mage.Mage90.rod_S[DmIndex];
				case 3: return Mage.Mage90.rod_H[DmIndex];
				case 4: return Mage.Mage90.rod_U[DmIndex];
			}
			return -1;
		}

		public int GetMage135(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Mage.Mage135.rod_D[DmIndex];
				case 2: return Mage.Mage135.rod_S[DmIndex];
				case 3: return Mage.Mage135.rod_H[DmIndex];
				case 4: return Mage.Mage135.rod_U[DmIndex];
			}
			return -1;
		}

		public int GetMage180(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Mage.Mage180.rod_D[DmIndex];
				case 2: return Mage.Mage180.rod_S[DmIndex];
				case 3: return Mage.Mage180.rod_H[DmIndex];
				case 4: return Mage.Mage180.rod_U[DmIndex];
			}
			return -1;
		}

		public int GetHbMage90(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Mage.HbMage90.rod_D[DmIndex];
				case 2: return Mage.HbMage90.rod_S[DmIndex];
				case 3: return Mage.HbMage90.rod_H[DmIndex];
				case 4: return Mage.HbMage90.rod_U[DmIndex];
			}
			return -1;
		}

		public int GetHbMage135(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Mage.HbMage135.rod_D[DmIndex];
				case 2: return Mage.HbMage135.rod_S[DmIndex];
				case 3: return Mage.HbMage135.rod_H[DmIndex];
				case 4: return Mage.HbMage135.rod_U[DmIndex];
			}
			return -1;
		}

		public int GetHbMage180(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Mage.HbMage180.rod_D[DmIndex];
				case 2: return Mage.HbMage180.rod_S[DmIndex];
				case 3: return Mage.HbMage180.rod_H[DmIndex];
				case 4: return Mage.HbMage180.rod_U[DmIndex];
			}
			return -1;
		}

		public int GetAncLen(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return AncLen.rod_D[DmIndex];
				case 2: return AncLen.rod_S[DmIndex];
				case 3: return AncLen.rod_H[DmIndex];
				case 4: return AncLen.rod_U[DmIndex];
			}
			return -1;
		}

		public int GetAncLen2(int DmIndex, int Strong)
		{
			int Dm = new RodNameList().RodList[DmIndex];
			int len1 = GetAncLen(DmIndex, Strong) * Dm + GetOEMAnchorNobi(DmIndex, Strong);
			int len2;
			switch (Strong)
			{
				default:
				case 1: len2 = AncLen.Len_D[DmIndex]; break;
				case 2: len2 = AncLen.Len_S[DmIndex]; break;
				case 3: len2 = AncLen.Len_H[DmIndex]; break;
				case 4: len2 = AncLen.Len_U[DmIndex]; break;
			}

			return Math.Max(len1, len2);
		}


		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 継手タイプ毎の継手間隔を返す
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public int GetJointDist(int JointType, int Dm)
		{
			int iJointType = JointType;
			var eJointType = (ATSCommon.JointType)JointType;

			if (iJointType == c.LAPHOOK) iJointType = c.ASSETSU;

			switch (eJointType)
			{
				case ATSCommon.JointType.Ace:
				case ATSCommon.JointType.Epoch:
				case ATSCommon.JointType.Boltops:
				case ATSCommon.JointType.TopsJoint:
				case ATSCommon.JointType.EGJoint:
				case ATSCommon.JointType.FreeF:
				case ATSCommon.JointType.FreeFS:
				case ATSCommon.JointType.Relay:
					iJointType = c.MACHINE;
					break;
			}


			int len1, len2;
			int length;
			try
			{
				len1 = Joint.Dist[iJointType].L1 * Dm;
				len2 = Joint.Dist[iJointType].len;
				length = len1 > len2 ? len1 : len2;
			}
			catch (Exception ex)
			{

				throw new Exception(ex.Message+"::Jointtype="+iJointType.ToString());
			}
			return length;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 継手タイプを返す
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public int GetJointType(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return Joint.JointKind.rod_D[DmIndex];
				case 2: return Joint.JointKind.rod_S[DmIndex];
				case 3: return Joint.JointKind.rod_H[DmIndex];
				case 4: return Joint.JointKind.rod_U[DmIndex];
			}
			return -1;
		}

		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		// 鉄筋強度を返す
		//////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		public int GetStrong(int DmIndex, int Strong)
		{
			switch (Strong)
			{
				case 1: return RodStrong.rod_D[DmIndex];
				case 2: return RodStrong.rod_S[DmIndex];
				case 3: return RodStrong.rod_H[DmIndex];
				case 4: return RodStrong.rod_U[DmIndex];
			}
			return -1;
		}

		public AKYotyouTypes GetTableType(int Dm, int Strong)
		{
			var RNL = new RodNameList();
			var index = RNL.GetRodIndex(Dm);
			int Kind = GetStrong(index, Strong);

			switch (Kind) {
				default: return AKYotyouTypes.Normal;
				case 685:
				case 785:
					return AKYotyouTypes.TTK;
				case 127:
				case 135:
					return AKYotyouTypes.Netsuren;
			}
		}


		#endregion

		#endregion
		// ↑↑↑
		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
		///////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
	
	
	}

	//---------------------------------------------------------------------------------------------------------------------
	/// <summary>
	/// データ型定義
	/// </summary>
	#region // データ型定義

	/*
	public class SideType{
		public GirderPosTypes Lo_pos; //内法の分割点 [0]:Lo/4 [1]:Lo/3 [2]:Lo/6 [3]:0.1Lo [4]:0.15Lo [5]:0.3Lo
		public int yotyou; //余長
	}
	*/
	
	public class RodDm{ //径と強度毎に設定が必要なもの
		public int[] rod_D = new int[12]; //1
		public int[] rod_S = new int[12]; //2
		public int[] rod_H = new int[12]; //3
		public int[] rod_U = new int[12]; //4
	}

	public class StirrupUtitugiPosition
	{
		public int JointLength; //ジョイント部分のラップ長さ
		public int Taiatsu //耐圧版の厚さ
		{
			get
			{
				return PositionH[0];
			}
			set
			{
				PositionH[0] = value;
			}
		}
		public int Dansu = 1; //打継回数
		public int Distance = 100; //打継位置からの空き
		public int[] PositionH = new int[10]; //打継位置

		/// <summary>
		/// コピー
		/// </summary>
		/// <param name="src"></param>
		/// <param name="des"></param>
		static public void Copy(StirrupUtitugiPosition src, StirrupUtitugiPosition des)
		{
			des.Dansu = src.Dansu;
			des.Distance = src.Distance;
			des.JointLength = src.JointLength;
			for (int i = 0; i < 10; i++) des.PositionH[i] = src.PositionH[i];
		}

		public StirrupUtitugiPosition Clone()
		{
			var item = (StirrupUtitugiPosition)this.MemberwiseClone();
			item.PositionH = new int[10];
			for (int i = 0; i < 10; i++) item.PositionH[i] = this.PositionH[i];

			return item;
		}
	}

	public class KaburiHeight
	{
		public int Value;
		public int Low;
		public int Hi
		{
			get
			{
				return Value - Low;
			}
		}
	}


	#endregion
	//---------------------------------------------------------------------------------------------------------------------

	#region PC仕様のデータ型定義

	public enum BlockPCTypes { Normal = 0, PC = 1 }
	public enum SpanPCTypes { Non = 0, Side = 1, Center = 2 } //PC の継ぎ手位置
	public enum EndPilJoints { Non = 0, InPil = 1 } // 終端の指示部材の中の継ぎ手を残すか

	public class PCJoint
	{
		public enum PosTypes { Side = 0, Axis = 1 }//Side:梁際 Axis:通り芯から
		public PosTypes PosType = PosTypes.Side;
		public int position = 1000; //**[mm]

		public PCJoint Clone()
		{
			var item = (PCJoint)this.MemberwiseClone();
			return item;
		}
	}
	public class PCJointCenter
	{
		public enum AlignTypes {
			/// <summary>
			/// 梁の中央
			/// </summary>
			Center = 0,
			/// <summary>
			/// 始端からCPCJointの位置
			/// </summary>
			StartSide = 1,
			/// <summary>
			/// 終端からCPCJointの位置
			/// </summary>
			EndSide = 2
		}
		public AlignTypes AlignType = AlignTypes.Center;
		public PCJoint CPCJoint = new PCJoint();

		public PCJointCenter Clone()
		{
			var item = (PCJointCenter)this.MemberwiseClone();
			item.CPCJoint = new PCJoint();
			item.CPCJoint = this.CPCJoint.Clone();

			return item;
		}
	}

	public class PCSpec
	{
		// 既定のPCタイプ
		public BlockPCTypes DefaultBodyType = BlockPCTypes.Normal;
		// 既定の継ぎ手位置
		public SpanPCTypes SpanPCType = SpanPCTypes.Side;
		//既定の指示部材上の継ぎ手
		public EndPilJoints EndPilJoint = EndPilJoints.Non;

		// 梁際のカプラ位置
		public PCJoint CSidePosition = new PCJoint();
		// 梁中央のカプラ位置
		public PCJointCenter CCenterPosition = new PCJointCenter();
	}

	#endregion
}
