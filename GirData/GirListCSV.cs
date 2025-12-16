using DataReadWrite;
using System;
using System.Data;
using System.Linq;


namespace GirData
{
	public class GirListCSV : GirList
	{
		public bool ReadList()
		{
			try
			{
				DataTable dt = ATSRecordedData.dt_GirList;
				if (dt.Rows.Count > 0)
				{
					for (int i = 0; i < dt.Rows.Count; i++)
					{
						#region 始端中央终端变量
						GirList.DataArray arr = new DataArray();
						GirList.DataArray.SideBase sidebaseSD = new DataArray.SideBase();//始端
						GirList.DataArray.SideBase sidebaseZY = new DataArray.SideBase();//中央
						GirList.DataArray.SideBase sidebaseXD = new DataArray.SideBase();//终端

						int count = 0;//始端的筋总数
						int count1 = 0;//中央的筋总数
						int count2 = 0;//终端的筋总数
						string flor = dt.Rows[i]["層"].ToString();
						string GirName = dt.Rows[i]["梁符号"].ToString();


						short B_s = short.Parse(dt.Rows[i]["コンクリート左端b"].ToString());//"B_s"
						short D_s = short.Parse(dt.Rows[i]["コンクリート左端D"].ToString()); //"D_s"
						short B_c = short.Parse(dt.Rows[i]["コンクリート中央b"].ToString()); //"B_c"
						short D_c = short.Parse(dt.Rows[i]["コンクリート中央D"].ToString()); //"D_c"
						short B_e = short.Parse(dt.Rows[i]["コンクリート右端b"].ToString());//"B_e"
						short D_e = short.Parse(dt.Rows[i]["コンクリート右端D"].ToString());//D_e


						string SD_SD_ZJTotalCount = dt.Rows[i]["主筋本数左上"].ToString(); //第一层和第二层数量字符串表示  x/x
						string SD_XD_ZJTotalCount = dt.Rows[i]["主筋本数左下"].ToString();//第一层和第二层数量字符串表示  x/x
						string ZY_SD_ZJTotalCount = dt.Rows[i]["主筋本数中央上"].ToString();//第一层和第二层数量字符串表示  x/x
						string ZY_XD_ZJTotalCount = dt.Rows[i]["主筋本数中央下"].ToString();//第一层和第二层数量字符串表示  x/x
						string XD_SD_ZJTotalCount = dt.Rows[i]["主筋本数右上"].ToString();//第一层和第二层数量字符串表示  x/x
						string XD_XD_ZJTotalCount = dt.Rows[i]["主筋本数右下"].ToString();//第一层和第二层数量字符串表示  x/x

						string SDS_ZJJ = dt.Rows[i]["主筋径左上"].ToString();
						string SDS_ZJJDM = SDS_ZJJ.Substring(1, SDS_ZJJ.Length - 1);


						string SDX_ZJJ = dt.Rows[i]["主筋径左下"].ToString();
						string SDX_ZJJDM = SDX_ZJJ.Substring(1, SDX_ZJJ.Length - 1);


						string ZYS_ZJJ = dt.Rows[i]["主筋径中央上"].ToString();
						string ZYS_ZJJDM = ZYS_ZJJ.Substring(1, ZYS_ZJJ.Length - 1);


						string ZYX_ZJJ = dt.Rows[i]["主筋径中央下"].ToString();
						string ZYX_ZJJDM = ZYX_ZJJ.Substring(1, ZYX_ZJJ.Length - 1);


						string XDS_ZJJ = dt.Rows[i]["主筋径右上"].ToString();
						string XDS_ZJJDM = XDS_ZJJ.Substring(1, XDS_ZJJ.Length - 1);


						string XDX_ZJJ = dt.Rows[i]["主筋径右下"].ToString();
						string XDX_ZJJDM = XDX_ZJJ.Substring(1, XDX_ZJJ.Length - 1);


						// 1:D 2:S 3:H 4:U
						int SDS_ZJJStrong = SDS_ZJJ.Substring(0, 1) == "D" ? 1 :
								SDS_ZJJ.Substring(0, 1) == "S" ? 2 :
								SDS_ZJJ.Substring(0, 1) == "H" ? 3 :
								SDS_ZJJ.Substring(0, 1) == "U" ? 4 : 0;
						// 1:D 2:S 3:H 4:U
						int SDX_ZJJStrong = SDX_ZJJ.Substring(0, 1) == "D" ? 1 :
								SDX_ZJJ.Substring(0, 1) == "S" ? 2 :
								SDX_ZJJ.Substring(0, 1) == "H" ? 3 :
								SDX_ZJJ.Substring(0, 1) == "U" ? 4 : 0;
						// 1:D 2:S 3:H 4:U
						int ZYS_ZJJStrong = ZYS_ZJJ.Substring(0, 1) == "D" ? 1 :
								ZYS_ZJJ.Substring(0, 1) == "S" ? 2 :
								ZYS_ZJJ.Substring(0, 1) == "H" ? 3 :
								ZYS_ZJJ.Substring(0, 1) == "U" ? 4 : 0;
						// 1:D 2:S 3:H 4:U
						string ZYX_ZJCL = dt.Rows[i]["主筋材料中央下"].ToString();
						int ZYX_ZJJStrong = ZYX_ZJJ.Substring(0, 1) == "D" ? 1 :
								ZYX_ZJJ.Substring(0, 1) == "S" ? 2 :
								ZYX_ZJJ.Substring(0, 1) == "H" ? 3 :
								ZYX_ZJJ.Substring(0, 1) == "U" ? 4 : 0;

						// 1:D 2:S 3:H 4:U
						int XDS_ZJJStrong = XDS_ZJJ.Substring(0, 1) == "D" ? 1 :
								XDS_ZJJ.Substring(0, 1) == "S" ? 2 :
								XDS_ZJJ.Substring(0, 1) == "H" ? 3 :
								XDS_ZJJ.Substring(0, 1) == "U" ? 4 : 0;

						// 1:D 2:S 3:H 4:U
						int XDX_ZJJStrong = XDX_ZJJ.Substring(0, 1) == "D" ? 1 :
								XDX_ZJJ.Substring(0, 1) == "S" ? 2 :
								XDX_ZJJ.Substring(0, 1) == "H" ? 3 :
								XDX_ZJJ.Substring(0, 1) == "U" ? 4 : 0;

						//int SD_LJCount = int.Parse(dt.Rows[i]["あばら筋左端本数"].ToString());//左端肋筋数量
						//string SD_LJJ = dt.Rows[i]["あばら筋左端径"].ToString();//左端肋筋直径
						//string SD_LJDM = SD_LJJ.Substring(1, SD_LJJ.Length - 1);
						//int SD_Pitch = int.Parse(dt.Rows[i]["あばら筋左端ピッチ"].ToString());

						//int ZY_LJCount = int.Parse(dt.Rows[i]["あばら筋中央本数"].ToString());
						//string ZY_LJJ = dt.Rows[i]["あばら筋中央径"].ToString();
						//string ZY_LJDM = ZY_LJJ.Substring(1, ZY_LJJ.Length - 1);
						//int ZY_Pitch = int.Parse(dt.Rows[i]["あばら筋中央ピッチ"].ToString());

						//int XD_LJCount = int.Parse(dt.Rows[i]["あばら筋右端本数"].ToString());
						//string XD_LJJ = dt.Rows[i]["あばら筋右端径"].ToString();
						//string XD_LJDM = XD_LJJ.Substring(1, XD_LJJ.Length - 1);
						//int XD_Pitch = int.Parse(dt.Rows[i]["あばら筋右端ピッチ"].ToString());

						//int SD_LJCLStrong = SD_LJJ.Substring(0, 1) == "D" ? 1 :
						//       SD_LJJ.Substring(0, 1) == "S" ? 2 :
						//       SD_LJJ.Substring(0, 1) == "H" ? 3 :
						//       SD_LJJ.Substring(0, 1) == "U" ? 4 : 0;


						//int ZY_LJCLStrong = ZY_LJJ.Substring(0, 1) == "D" ? 1 :
						//       ZY_LJJ.Substring(0, 1) == "S" ? 2 :
						//       ZY_LJJ.Substring(0, 1) == "H" ? 3 :
						//       ZY_LJJ.Substring(0, 1) == "U" ? 4 : 0;


						//int XD_LJCLStrong = XD_LJJ.Substring(0, 1) == "D" ? 1 :
						//       XD_LJJ.Substring(0, 1) == "S" ? 2 :
						//       XD_LJJ.Substring(0, 1) == "H" ? 3 :
						//       XD_LJJ.Substring(0, 1) == "U" ? 4 : 0;


						#endregion


						#region  左端

						//切割字符穿分别给主筋本数左上 的第一层和第二层赋值
						string[] SD_SD_ZJTotalCountListstr = SD_SD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] SD_SD_ZJTotalCountList = Array.ConvertAll<string, int>(SD_SD_ZJTotalCountListstr, s => int.Parse(s));

						//切割字符穿分别给主筋本数左下 的第一层和第二层赋值
						string[] SD_XD_ZJTotalCountListstr = SD_XD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] SD_XD_ZJTotalCountList = Array.ConvertAll<string, int>(SD_XD_ZJTotalCountListstr, s => int.Parse(s));

						#region 确定列数
						int agvNum;  //固定的水平方向的点个数 
						if (SD_SD_ZJTotalCountList.Max() >= SD_XD_ZJTotalCountList.Max())
						{
							agvNum = SD_SD_ZJTotalCountList.Max();
						}
						else
						{
							agvNum = SD_XD_ZJTotalCountList.Max();
						}
						#endregion

						#region  始段上方主筋
						// 主筋行间距
						float[] gridHeiht0 = new float[200];

						for (int sd_s = 0; sd_s < SD_SD_ZJTotalCountList.Length; sd_s++)
						{
							int SD_SD_ZJCount = SD_SD_ZJTotalCountList[sd_s];
							#region 从左往右依次画的画法
							//for (int y = 0; y < SD_SD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(SDS_ZJJDM);//主筋直径
							//    rodBase.st = (short)SDS_ZJJStrong;//主筋强度
							//    rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
							//    rodBase.Grid = new short[] { (short)y, (short)sd_s };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseSD.Rod[count] = rodBase;
							//    count++;
							//}
							#endregion

							#region  左右左右的画法
							int[] doubleNum = new int[2];
							int begin = 0;
							int change = 0;

							while (begin < SD_SD_ZJCount)  // 上1主筋，主筋从两边往中间靠
							{
								if (begin == SD_SD_ZJCount) break;
								doubleNum[0] = 0 + change;
								doubleNum[1] = agvNum - 1 - change;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(SDS_ZJJDM);//主筋直径
								rodBase.st = (short)SDS_ZJJStrong;//主筋强度
								rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase.Grid = new short[] { (short)doubleNum[0], (short)sd_s };//グリッドの位置
								if (begin < SD_SD_ZJCount)
								{
									bool flag = true;
									if (flag)
									{
										sidebaseSD.Rod[count] = rodBase;
										count++;
										begin++;
									}

								}
								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(SDS_ZJJDM);//主筋直径
								rodBase2.st = (short)SDS_ZJJStrong;//主筋强度
								rodBase2.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase2.Grid = new short[] { (short)doubleNum[1], (short)sd_s };//グリッドの位置
								if (begin < SD_SD_ZJCount)
								{
									bool flag = true;
									if (flag)
									{
										sidebaseSD.Rod[count] = rodBase2;
										count++;
										begin++;
									}

								}
								change++;
							}
							#endregion
							if (sd_s != 0)
							{
								gridHeiht0[sd_s - 1] = (float)(float.Parse(SDS_ZJJDM) * 2.5);
							}
						}
						#endregion

						#region 始段下方主筋 
						for (int sd_x = 0; sd_x < SD_XD_ZJTotalCountList.Length; sd_x++)
						{
							int SD_XD_ZJCount = SD_XD_ZJTotalCountList[sd_x];
							#region  从左往右依次画的画法
							//for (int y = 0; y < SD_XD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(SDX_ZJJDM);
							//    rodBase.st = (short)SDX_ZJJStrong;
							//    rodBase.cat = RodCategorys.Shita;
							//    rodBase.Grid = new short[] { (short)y, (short)(SD_SD_ZJTotalCountList.Count()+ SD_XD_ZJTotalCountList.Count()-1-sd_x ) };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseSD.Rod[count] = rodBase;
							//    count++;
							//}
							#endregion

							#region  左右左右的画法
							int[] doubleNum_up = new int[2];
							int begin_up = 0;
							int change_up = 0;
							while (begin_up < SD_XD_ZJCount)
							{
								if (begin_up == SD_XD_ZJCount) break;

								doubleNum_up[0] = 0 + change_up;
								doubleNum_up[1] = agvNum - 1 - change_up;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(SDX_ZJJDM);
								rodBase.st = (short)SDX_ZJJStrong;
								rodBase.cat = RodCategorys.Shita;
								rodBase.Grid = new short[] { (short)doubleNum_up[0], (short)(SD_SD_ZJTotalCountList.Count() + SD_XD_ZJTotalCountList.Count() - 1 - sd_x) };
								if (begin_up < SD_XD_ZJCount)
								{
									sidebaseSD.Rod[count] = rodBase;
									count++;
									begin_up++;
								}

								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(SDX_ZJJDM);
								rodBase2.st = (short)SDX_ZJJStrong;
								rodBase2.cat = RodCategorys.Shita;
								rodBase2.Grid = new short[] { (short)doubleNum_up[1], (short)(SD_SD_ZJTotalCountList.Count() + SD_XD_ZJTotalCountList.Count() - 1 - sd_x) };
								if (begin_up < SD_XD_ZJCount)
								{
									sidebaseSD.Rod[count] = rodBase2;
									count++;
									begin_up++;
								}
								change_up++;
							}
							#endregion

							if (sd_x != 0)
							{
								gridHeiht0[sd_x - 1 + SD_SD_ZJTotalCountList.Length] = (float)(float.Parse(SDX_ZJJDM) * 2.5);
							}
						}
						#endregion

						sidebaseSD.BodyWid = new short[] { B_s, D_s };
						sidebaseSD.RodMax = (short)(count);//筋总数
						sidebaseSD.GridMax = new short[] { (short)(agvNum), (short)(SD_SD_ZJTotalCountList.Count() + SD_XD_ZJTotalCountList.Count()) };//相当于行数和列竖
																																					   // sidebaseSD.HabadomeMax = 1;//肋筋总数
						sidebaseSD.StrDm = 13;
						sidebaseSD.StrPitch = 200;
						sidebaseSD.StrStrong = 1;
						arr.Side[0] = sidebaseSD;
						arr.Side[0].GridHi = gridHeiht0;
						#endregion


						#region  中央（画法与始端一致）
						//切割字符穿分别给主筋本数左上其余层赋值
						string[] ZY_SD_ZJTotalCountListstr = ZY_SD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] ZY_SD_ZJTotalCountList = Array.ConvertAll<string, int>(ZY_SD_ZJTotalCountListstr, s => int.Parse(s));

						//切割字符穿分别给主筋本数左下 其余层赋值
						string[] ZY_XD_ZJTotalCountListstr = ZY_XD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] ZY_XD_ZJTotalCountList = Array.ConvertAll<string, int>(ZY_XD_ZJTotalCountListstr, s => int.Parse(s));

						#region 确定列数
						int ZY_agvNum;  //固定的水平方向的点个数 
						if (ZY_SD_ZJTotalCountList.Max() >= ZY_XD_ZJTotalCountList.Max())
						{
							ZY_agvNum = ZY_SD_ZJTotalCountList.Max();
						}
						else
						{
							ZY_agvNum = ZY_XD_ZJTotalCountList.Max();
						}
						#endregion

						#region  中央上方主筋
						// 主筋行间距
						float[] gridHeiht1 = new float[200];
						for (int ZY_s = 0; ZY_s < ZY_SD_ZJTotalCountList.Length; ZY_s++)
						{
							int ZY_SD_ZJCount = ZY_SD_ZJTotalCountList[ZY_s];
							#region 从左往右依次画的画法
							//for (int y = 0; y < ZY_SD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(ZYS_ZJJDM);//主筋直径
							//    rodBase.st = (short)ZYS_ZJJStrong;//主筋强度
							//    rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
							//    rodBase.Grid = new short[] { (short)y, (short)ZY_s };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseZY.Rod[count1] = rodBase;
							//    count1++;
							//}
							#endregion

							#region 左右左右的画法
							int[] ZY_doubleNum = new int[2];
							int ZY_begin = 0;
							int ZY_change = 0;

							while (ZY_begin < ZY_SD_ZJCount)  // 上1主筋，主筋从两边往中间靠
							{
								if (ZY_begin == ZY_SD_ZJCount) break;
								ZY_doubleNum[0] = 0 + ZY_change;
								ZY_doubleNum[1] = ZY_agvNum - 1 - ZY_change;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(ZYS_ZJJDM);//主筋直径
								rodBase.st = (short)ZYS_ZJJStrong;//主筋强度
								rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase.Grid = new short[] { (short)ZY_doubleNum[0], (short)ZY_s };//グリッドの位置
								if (ZY_begin < ZY_SD_ZJCount)
								{
									sidebaseZY.Rod[count1] = rodBase;
									count1++;
									ZY_begin++;
								}
								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(ZYS_ZJJDM);//主筋直径
								rodBase2.st = (short)ZYS_ZJJStrong;//主筋强度
								rodBase2.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase2.Grid = new short[] { (short)ZY_doubleNum[1], (short)ZY_s };//グリッドの位置
								if (ZY_begin < ZY_SD_ZJCount)
								{
									sidebaseZY.Rod[count1] = rodBase2;
									count1++;
									ZY_begin++;
								}
								ZY_change++;
							}


							#endregion

							if (ZY_s != 0)
							{
								gridHeiht1[ZY_s - 1] = (float)(float.Parse(ZYS_ZJJDM) * 2.5);
							}
						}
						#endregion

						#region 中央下方主筋 
						for (int ZY_x = 0; ZY_x < ZY_XD_ZJTotalCountList.Length; ZY_x++)
						{
							int ZY_XD_ZJCount = ZY_XD_ZJTotalCountList[ZY_x];
							#region 从左往右依次排的画法
							//for (int y = 0; y < ZY_XD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(ZYX_ZJJDM);
							//    rodBase.st = (short)ZYX_ZJJStrong;
							//    rodBase.cat = RodCategorys.Shita;
							//    rodBase.Grid = new short[] { (short)y, (short)(ZY_SD_ZJTotalCountList.Count() + ZY_XD_ZJTotalCountList.Count() - 1 - ZY_x) };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseZY.Rod[count] = rodBase;
							//    count1++;
							//}
							#endregion

							#region  左右左右的画法
							int[] ZY_doubleNum_up = new int[2];
							int ZY_begin_up = 0;
							int ZY_change_up = 0;
							while (ZY_begin_up < ZY_XD_ZJCount)
							{
								if (ZY_begin_up == ZY_XD_ZJCount) break;

								ZY_doubleNum_up[0] = 0 + ZY_change_up;
								ZY_doubleNum_up[1] = ZY_agvNum - 1 - ZY_change_up;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(ZYX_ZJJDM);
								rodBase.st = (short)ZYX_ZJJStrong;
								rodBase.cat = RodCategorys.Shita;
								rodBase.Grid = new short[] { (short)ZY_doubleNum_up[0], (short)(ZY_SD_ZJTotalCountList.Count() + ZY_XD_ZJTotalCountList.Count() - 1 - ZY_x) };
								if (ZY_begin_up < ZY_XD_ZJCount)
								{
									sidebaseZY.Rod[count1] = rodBase;
									count1++;
									ZY_begin_up++;
								}

								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(ZYX_ZJJDM);
								rodBase2.st = (short)ZYX_ZJJStrong;
								rodBase2.cat = RodCategorys.Shita;
								rodBase2.Grid = new short[] { (short)ZY_doubleNum_up[1], (short)(ZY_SD_ZJTotalCountList.Count() + ZY_XD_ZJTotalCountList.Count() - 1 - ZY_x) };
								if (ZY_begin_up < ZY_XD_ZJCount)
								{
									sidebaseZY.Rod[count1] = rodBase2;
									count1++;
									ZY_begin_up++;
								}
								ZY_change_up++;
							}
							#endregion

							if (ZY_x != 0)
							{
								gridHeiht1[ZY_x - 1 + ZY_SD_ZJTotalCountList.Length] = (float)(float.Parse(ZYX_ZJJDM) * 2.5);
							}
						}
						#endregion


						sidebaseZY.BodyWid = new short[] { B_c, D_c };
						sidebaseZY.RodMax = (short)(count1);//筋总数
						sidebaseZY.GridMax = new short[] { (short)(ZY_agvNum), (short)(ZY_SD_ZJTotalCountList.Count() + ZY_XD_ZJTotalCountList.Count()) };//相当于行数和列竖
																																						  //sidebaseZY.HabadomeMax = 1;//肋筋总数                                                                                                                               // sidebaseZY.HabadomeMax = (short)(ZY_LJCount);//肋筋总数
						sidebaseZY.StrDm = 13;
						sidebaseZY.StrPitch = 200;
						sidebaseZY.StrStrong = 1;
						arr.Side[1] = sidebaseZY;
						arr.Side[1].GridHi = gridHeiht1;
						#endregion


						#region  下端（画法与始端一致）

						//切割字符穿分别给主筋本数左上其余层赋值
						string[] XD_SD_ZJTotalCountListstr = XD_SD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] XD_SD_ZJTotalCountList = Array.ConvertAll<string, int>(XD_SD_ZJTotalCountListstr, s => int.Parse(s));

						//切割字符穿分别给主筋本数左下 其余层赋值
						string[] XD_XD_ZJTotalCountListstr = XD_XD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] XD_XD_ZJTotalCountList = Array.ConvertAll<string, int>(XD_XD_ZJTotalCountListstr, s => int.Parse(s));

						#region 确定列数
						int XD_agvNum;  //固定的水平方向的点个数 
						if (XD_SD_ZJTotalCountList.Max() >= XD_XD_ZJTotalCountList.Max())
						{
							XD_agvNum = XD_SD_ZJTotalCountList.Max();
						}
						else
						{
							XD_agvNum = XD_XD_ZJTotalCountList.Max();
						}
						#endregion

						#region  下端上方主筋
						float[] gridHeiht2 = new float[200];
						for (int XD_s = 0; XD_s < XD_SD_ZJTotalCountList.Length; XD_s++)
						{
							int XD_SD_ZJCount = XD_SD_ZJTotalCountList[XD_s];
							#region 从左往右依次画的画法
							//for (int y = 0; y < XD_SD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(XDS_ZJJDM);//主筋直径
							//    rodBase.st = (short)XDS_ZJJStrong;//主筋强度
							//    rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
							//    rodBase.Grid = new short[] { (short)y, (short)XD_s };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseXD.Rod[count2] = rodBase;
							//    count2++;
							//}
							#endregion

							#region 左右左右的画法 
							int[] XD_doubleNum = new int[2];
							int XD_begin = 0;
							int XD_change = 0;

							while (XD_begin < XD_SD_ZJCount)  // 上1主筋，主筋从两边往中间靠
							{
								if (XD_begin == XD_SD_ZJCount) break;
								XD_doubleNum[0] = 0 + XD_change;
								XD_doubleNum[1] = XD_agvNum - 1 - XD_change;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(XDS_ZJJDM);//主筋直径
								rodBase.st = (short)XDS_ZJJStrong;//主筋强度
								rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase.Grid = new short[] { (short)XD_doubleNum[0], (short)XD_s };//グリッドの位置
								if (XD_begin < XD_SD_ZJCount)
								{
									sidebaseXD.Rod[count2] = rodBase;
									count2++;
									XD_begin++;
								}
								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(XDS_ZJJDM);//主筋直径
								rodBase2.st = (short)XDS_ZJJStrong;//主筋强度
								rodBase2.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase2.Grid = new short[] { (short)XD_doubleNum[1], (short)XD_s };//グリッドの位置
								if (XD_begin < XD_SD_ZJCount)
								{
									sidebaseXD.Rod[count2] = rodBase2;
									count2++;
									XD_begin++;
								}
								XD_change++;
							}
							#endregion

							if (XD_s != 0)
							{
								gridHeiht2[XD_s - 1] = (float)(float.Parse(XDS_ZJJDM) * 2.5);
							}
						}
						#endregion

						#region 下端下方主筋 
						for (int XD_x = 0; XD_x < XD_XD_ZJTotalCountList.Length; XD_x++)
						{
							int XD_XD_ZJCount = XD_XD_ZJTotalCountList[XD_x];
							#region 从左往右依次画的画法
							//for (int y = 0; y < XD_XD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(XDX_ZJJDM);
							//    rodBase.st = (short)XDX_ZJJStrong;
							//    rodBase.cat = RodCategorys.Shita;
							//    rodBase.Grid = new short[] { (short)y, (short)(XD_SD_ZJTotalCountList.Count() + XD_XD_ZJTotalCountList.Count() - 1 - XD_x) };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseXD.Rod[count2] = rodBase;
							//    count2++;
							//}
							#endregion

							#region  左右左右的画法
							int[] XD_doubleNum_up = new int[2];
							int XD_begin_up = 0;
							int XD_change_up = 0;
							while (XD_begin_up < XD_XD_ZJCount)
							{
								if (XD_begin_up == XD_XD_ZJCount) break;

								XD_doubleNum_up[0] = 0 + XD_change_up;
								XD_doubleNum_up[1] = XD_agvNum - 1 - XD_change_up;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(XDX_ZJJDM);
								rodBase.st = (short)XDX_ZJJStrong;
								rodBase.cat = RodCategorys.Shita;
								rodBase.Grid = new short[] { (short)XD_doubleNum_up[0], (short)(XD_SD_ZJTotalCountList.Count() + XD_XD_ZJTotalCountList.Count() - 1 - XD_x) };
								if (XD_begin_up < XD_XD_ZJCount)
								{
									sidebaseXD.Rod[count2] = rodBase;
									count2++;
									XD_begin_up++;
								}

								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(XDX_ZJJDM);
								rodBase2.st = (short)XDX_ZJJStrong;
								rodBase2.cat = RodCategorys.Shita;
								rodBase2.Grid = new short[] { (short)XD_doubleNum_up[1], (short)(XD_SD_ZJTotalCountList.Count() + XD_XD_ZJTotalCountList.Count() - 1 - XD_x) };
								if (XD_begin_up < XD_XD_ZJCount)
								{
									sidebaseXD.Rod[count2] = rodBase2;
									count2++;
									XD_begin_up++;
								}
								XD_change_up++;
							}
							#endregion

							if (XD_x != 0)
							{
								gridHeiht2[XD_x - 1 + XD_SD_ZJTotalCountList.Length] = (float)(float.Parse(XDX_ZJJDM) * 2.5);
							}
						}
						#endregion


						sidebaseXD.BodyWid = new short[] { B_e, D_e };
						sidebaseXD.RodMax = (short)(count2);//筋总数
						sidebaseXD.GridMax = new short[] { (short)(XD_agvNum), (short)(XD_SD_ZJTotalCountList.Count() + XD_XD_ZJTotalCountList.Count()) };//相当于行数和列竖
																																						  // sidebaseXD.HabadomeMax = 1;//肋筋总数
						sidebaseXD.StrDm = 13;
						sidebaseXD.StrPitch = 200;
						sidebaseXD.StrStrong = 1;
						arr.Side[2] = sidebaseXD;
						arr.Side[2].GridHi = gridHeiht2;
						#endregion

						arr.sideorder = new short[] { 10, 1, 11 };//左段   中央   右端
						arr.flor = flor;//.Substring(0, flor.Length - 1);//层
						arr.name = GirName;
						arr.state = 0;
						arr.LastEditTime = DateTime.Now.ToFileTime().ToString();
						arr.GirType = ReturnGirType(GirName);

						Data.Add(arr);
					}

				}
			}
			catch (Exception ex)
			{
				return false;
			}
			return true;
		}

		public bool ReadList(ref GirList girList)
		{
			try
			{
				DataTable dt = ATSRecordedData.dt_GirList;
				if (dt.Rows.Count > 0)
				{
					for (int i = 0; i < dt.Rows.Count; i++)
					{
						#region 始端中央终端变量
						GirList.DataArray arr = new DataArray();
						GirList.DataArray.SideBase sidebaseSD = new DataArray.SideBase();//始端
						GirList.DataArray.SideBase sidebaseZY = new DataArray.SideBase();//中央
						GirList.DataArray.SideBase sidebaseXD = new DataArray.SideBase();//终端

						int count = 0;//始端的筋总数
						int count1 = 0;//中央的筋总数
						int count2 = 0;//终端的筋总数
						string flor = dt.Rows[i]["層"].ToString();
						string GirName = dt.Rows[i]["梁符号"].ToString();


						short B_s = short.Parse(dt.Rows[i]["コンクリート左端b"].ToString());//"B_s"
						short D_s = short.Parse(dt.Rows[i]["コンクリート左端D"].ToString()); //"D_s"
						short B_c = short.Parse(dt.Rows[i]["コンクリート中央b"].ToString()); //"B_c"
						short D_c = short.Parse(dt.Rows[i]["コンクリート中央D"].ToString()); //"D_c"
						short B_e = short.Parse(dt.Rows[i]["コンクリート右端b"].ToString());//"B_e"
						short D_e = short.Parse(dt.Rows[i]["コンクリート右端D"].ToString());//D_e


						string SD_SD_ZJTotalCount = dt.Rows[i]["主筋本数左上"].ToString(); //第一层和第二层数量字符串表示  x/x
						string SD_XD_ZJTotalCount = dt.Rows[i]["主筋本数左下"].ToString();//第一层和第二层数量字符串表示  x/x
						string ZY_SD_ZJTotalCount = dt.Rows[i]["主筋本数中央上"].ToString();//第一层和第二层数量字符串表示  x/x
						string ZY_XD_ZJTotalCount = dt.Rows[i]["主筋本数中央下"].ToString();//第一层和第二层数量字符串表示  x/x
						string XD_SD_ZJTotalCount = dt.Rows[i]["主筋本数右上"].ToString();//第一层和第二层数量字符串表示  x/x
						string XD_XD_ZJTotalCount = dt.Rows[i]["主筋本数右下"].ToString();//第一层和第二层数量字符串表示  x/x

						string SDS_ZJJ = dt.Rows[i]["主筋径左上"].ToString();
						string SDS_ZJJDM = SDS_ZJJ.Substring(1, SDS_ZJJ.Length - 1);


						string SDX_ZJJ = dt.Rows[i]["主筋径左下"].ToString();
						string SDX_ZJJDM = SDX_ZJJ.Substring(1, SDX_ZJJ.Length - 1);


						string ZYS_ZJJ = dt.Rows[i]["主筋径中央上"].ToString();
						string ZYS_ZJJDM = ZYS_ZJJ.Substring(1, ZYS_ZJJ.Length - 1);


						string ZYX_ZJJ = dt.Rows[i]["主筋径中央下"].ToString();
						string ZYX_ZJJDM = ZYX_ZJJ.Substring(1, ZYX_ZJJ.Length - 1);


						string XDS_ZJJ = dt.Rows[i]["主筋径右上"].ToString();
						string XDS_ZJJDM = XDS_ZJJ.Substring(1, XDS_ZJJ.Length - 1);


						string XDX_ZJJ = dt.Rows[i]["主筋径右下"].ToString();
						string XDX_ZJJDM = XDX_ZJJ.Substring(1, XDX_ZJJ.Length - 1);


						// 1:D 2:S 3:H 4:U
						int SDS_ZJJStrong = SDS_ZJJ.Substring(0, 1) == "D" ? 1 :
								SDS_ZJJ.Substring(0, 1) == "S" ? 2 :
								SDS_ZJJ.Substring(0, 1) == "H" ? 3 :
								SDS_ZJJ.Substring(0, 1) == "U" ? 4 : 0;
						// 1:D 2:S 3:H 4:U
						int SDX_ZJJStrong = SDX_ZJJ.Substring(0, 1) == "D" ? 1 :
								SDX_ZJJ.Substring(0, 1) == "S" ? 2 :
								SDX_ZJJ.Substring(0, 1) == "H" ? 3 :
								SDX_ZJJ.Substring(0, 1) == "U" ? 4 : 0;
						// 1:D 2:S 3:H 4:U
						int ZYS_ZJJStrong = ZYS_ZJJ.Substring(0, 1) == "D" ? 1 :
								ZYS_ZJJ.Substring(0, 1) == "S" ? 2 :
								ZYS_ZJJ.Substring(0, 1) == "H" ? 3 :
								ZYS_ZJJ.Substring(0, 1) == "U" ? 4 : 0;
						// 1:D 2:S 3:H 4:U
						string ZYX_ZJCL = dt.Rows[i]["主筋材料中央下"].ToString();
						int ZYX_ZJJStrong = ZYX_ZJJ.Substring(0, 1) == "D" ? 1 :
								ZYX_ZJJ.Substring(0, 1) == "S" ? 2 :
								ZYX_ZJJ.Substring(0, 1) == "H" ? 3 :
								ZYX_ZJJ.Substring(0, 1) == "U" ? 4 : 0;

						// 1:D 2:S 3:H 4:U
						int XDS_ZJJStrong = XDS_ZJJ.Substring(0, 1) == "D" ? 1 :
								XDS_ZJJ.Substring(0, 1) == "S" ? 2 :
								XDS_ZJJ.Substring(0, 1) == "H" ? 3 :
								XDS_ZJJ.Substring(0, 1) == "U" ? 4 : 0;

						// 1:D 2:S 3:H 4:U
						int XDX_ZJJStrong = XDX_ZJJ.Substring(0, 1) == "D" ? 1 :
								XDX_ZJJ.Substring(0, 1) == "S" ? 2 :
								XDX_ZJJ.Substring(0, 1) == "H" ? 3 :
								XDX_ZJJ.Substring(0, 1) == "U" ? 4 : 0;

						//int SD_LJCount = int.Parse(dt.Rows[i]["あばら筋左端本数"].ToString());//左端肋筋数量
						//string SD_LJJ = dt.Rows[i]["あばら筋左端径"].ToString();//左端肋筋直径
						//string SD_LJDM = SD_LJJ.Substring(1, SD_LJJ.Length - 1);
						//int SD_Pitch = int.Parse(dt.Rows[i]["あばら筋左端ピッチ"].ToString());

						//int ZY_LJCount = int.Parse(dt.Rows[i]["あばら筋中央本数"].ToString());
						//string ZY_LJJ = dt.Rows[i]["あばら筋中央径"].ToString();
						//string ZY_LJDM = ZY_LJJ.Substring(1, ZY_LJJ.Length - 1);
						//int ZY_Pitch = int.Parse(dt.Rows[i]["あばら筋中央ピッチ"].ToString());

						//int XD_LJCount = int.Parse(dt.Rows[i]["あばら筋右端本数"].ToString());
						//string XD_LJJ = dt.Rows[i]["あばら筋右端径"].ToString();
						//string XD_LJDM = XD_LJJ.Substring(1, XD_LJJ.Length - 1);
						//int XD_Pitch = int.Parse(dt.Rows[i]["あばら筋右端ピッチ"].ToString());

						//int SD_LJCLStrong = SD_LJJ.Substring(0, 1) == "D" ? 1 :
						//       SD_LJJ.Substring(0, 1) == "S" ? 2 :
						//       SD_LJJ.Substring(0, 1) == "H" ? 3 :
						//       SD_LJJ.Substring(0, 1) == "U" ? 4 : 0;


						//int ZY_LJCLStrong = ZY_LJJ.Substring(0, 1) == "D" ? 1 :
						//       ZY_LJJ.Substring(0, 1) == "S" ? 2 :
						//       ZY_LJJ.Substring(0, 1) == "H" ? 3 :
						//       ZY_LJJ.Substring(0, 1) == "U" ? 4 : 0;


						//int XD_LJCLStrong = XD_LJJ.Substring(0, 1) == "D" ? 1 :
						//       XD_LJJ.Substring(0, 1) == "S" ? 2 :
						//       XD_LJJ.Substring(0, 1) == "H" ? 3 :
						//       XD_LJJ.Substring(0, 1) == "U" ? 4 : 0;


						#endregion


						#region  左端

						//切割字符穿分别给主筋本数左上 的第一层和第二层赋值
						string[] SD_SD_ZJTotalCountListstr = SD_SD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] SD_SD_ZJTotalCountList = Array.ConvertAll<string, int>(SD_SD_ZJTotalCountListstr, s => int.Parse(s));

						//切割字符穿分别给主筋本数左下 的第一层和第二层赋值
						string[] SD_XD_ZJTotalCountListstr = SD_XD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] SD_XD_ZJTotalCountList = Array.ConvertAll<string, int>(SD_XD_ZJTotalCountListstr, s => int.Parse(s));

						#region 确定列数
						int agvNum;  //固定的水平方向的点个数 
						if (SD_SD_ZJTotalCountList.Max() >= SD_XD_ZJTotalCountList.Max())
						{
							agvNum = SD_SD_ZJTotalCountList.Max();
						}
						else
						{
							agvNum = SD_XD_ZJTotalCountList.Max();
						}
						#endregion

						#region  始段上方主筋
						for (int sd_s = 0; sd_s < SD_SD_ZJTotalCountList.Length; sd_s++)
						{
							int SD_SD_ZJCount = SD_SD_ZJTotalCountList[sd_s];
							#region 从左往右依次画的画法
							//for (int y = 0; y < SD_SD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(SDS_ZJJDM);//主筋直径
							//    rodBase.st = (short)SDS_ZJJStrong;//主筋强度
							//    rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
							//    rodBase.Grid = new short[] { (short)y, (short)sd_s };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseSD.Rod[count] = rodBase;
							//    count++;
							//}
							#endregion

							#region  左右左右的画法
							int[] doubleNum = new int[2];
							int begin = 0;
							int change = 0;

							while (begin < SD_SD_ZJCount)  // 上1主筋，主筋从两边往中间靠
							{
								if (begin == SD_SD_ZJCount) break;
								doubleNum[0] = 0 + change;
								doubleNum[1] = agvNum - 1 - change;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(SDS_ZJJDM);//主筋直径
								rodBase.st = (short)SDS_ZJJStrong;//主筋强度
								rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase.Grid = new short[] { (short)doubleNum[0], (short)sd_s };//グリッドの位置
								if (begin < SD_SD_ZJCount)
								{
									bool flag = true;
									if (flag)
									{
										sidebaseSD.Rod[count] = rodBase;
										count++;
										begin++;
									}

								}
								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(SDS_ZJJDM);//主筋直径
								rodBase2.st = (short)SDS_ZJJStrong;//主筋强度
								rodBase2.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase2.Grid = new short[] { (short)doubleNum[1], (short)sd_s };//グリッドの位置
								if (begin < SD_SD_ZJCount)
								{
									bool flag = true;
									if (flag)
									{
										sidebaseSD.Rod[count] = rodBase2;
										count++;
										begin++;
									}

								}
								change++;
							}
							#endregion
						}
						#endregion

						#region 始段下方主筋 
						for (int sd_x = 0; sd_x < SD_XD_ZJTotalCountList.Length; sd_x++)
						{
							int SD_XD_ZJCount = SD_XD_ZJTotalCountList[sd_x];
							#region  从左往右依次画的画法
							//for (int y = 0; y < SD_XD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(SDX_ZJJDM);
							//    rodBase.st = (short)SDX_ZJJStrong;
							//    rodBase.cat = RodCategorys.Shita;
							//    rodBase.Grid = new short[] { (short)y, (short)(SD_SD_ZJTotalCountList.Count()+ SD_XD_ZJTotalCountList.Count()-1-sd_x ) };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseSD.Rod[count] = rodBase;
							//    count++;
							//}
							#endregion

							#region  左右左右的画法
							int[] doubleNum_up = new int[2];
							int begin_up = 0;
							int change_up = 0;
							while (begin_up < SD_XD_ZJCount)
							{
								if (begin_up == SD_XD_ZJCount) break;

								doubleNum_up[0] = 0 + change_up;
								doubleNum_up[1] = agvNum - 1 - change_up;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(SDX_ZJJDM);
								rodBase.st = (short)SDX_ZJJStrong;
								rodBase.cat = RodCategorys.Shita;
								rodBase.Grid = new short[] { (short)doubleNum_up[0], (short)(SD_SD_ZJTotalCountList.Count() + SD_XD_ZJTotalCountList.Count() - 1 - sd_x) };
								if (begin_up < SD_XD_ZJCount)
								{
									sidebaseSD.Rod[count] = rodBase;
									count++;
									begin_up++;
								}

								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(SDX_ZJJDM);
								rodBase2.st = (short)SDX_ZJJStrong;
								rodBase2.cat = RodCategorys.Shita;
								rodBase2.Grid = new short[] { (short)doubleNum_up[1], (short)(SD_SD_ZJTotalCountList.Count() + SD_XD_ZJTotalCountList.Count() - 1 - sd_x) };
								if (begin_up < SD_XD_ZJCount)
								{
									sidebaseSD.Rod[count] = rodBase2;
									count++;
									begin_up++;
								}
								change_up++;
							}
							#endregion

						}
						#endregion

						sidebaseSD.BodyWid = new short[] { B_s, D_s };
						sidebaseSD.RodMax = (short)(count);//筋总数
						sidebaseSD.GridMax = new short[] { (short)(agvNum), (short)(SD_SD_ZJTotalCountList.Count() + SD_XD_ZJTotalCountList.Count()) };//相当于行数和列竖
																																					   // sidebaseSD.HabadomeMax = 1;//肋筋总数
						sidebaseSD.StrDm = 13;
						sidebaseSD.StrPitch = 200;
						sidebaseSD.StrStrong = 1;
						arr.Side[0] = sidebaseSD;
						#endregion


						#region  中央（画法与始端一致）
						//切割字符穿分别给主筋本数左上其余层赋值
						string[] ZY_SD_ZJTotalCountListstr = ZY_SD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] ZY_SD_ZJTotalCountList = Array.ConvertAll<string, int>(ZY_SD_ZJTotalCountListstr, s => int.Parse(s));

						//切割字符穿分别给主筋本数左下 其余层赋值
						string[] ZY_XD_ZJTotalCountListstr = ZY_XD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] ZY_XD_ZJTotalCountList = Array.ConvertAll<string, int>(ZY_XD_ZJTotalCountListstr, s => int.Parse(s));

						#region 确定列数
						int ZY_agvNum;  //固定的水平方向的点个数 
						if (ZY_SD_ZJTotalCountList.Max() >= ZY_XD_ZJTotalCountList.Max())
						{
							ZY_agvNum = ZY_SD_ZJTotalCountList.Max();
						}
						else
						{
							ZY_agvNum = ZY_XD_ZJTotalCountList.Max();
						}
						#endregion

						#region  中央上方主筋
						for (int ZY_s = 0; ZY_s < ZY_SD_ZJTotalCountList.Length; ZY_s++)
						{
							int ZY_SD_ZJCount = ZY_SD_ZJTotalCountList[ZY_s];
							#region 从左往右依次画的画法
							//for (int y = 0; y < ZY_SD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(ZYS_ZJJDM);//主筋直径
							//    rodBase.st = (short)ZYS_ZJJStrong;//主筋强度
							//    rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
							//    rodBase.Grid = new short[] { (short)y, (short)ZY_s };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseZY.Rod[count1] = rodBase;
							//    count1++;
							//}
							#endregion

							#region 左右左右的画法
							int[] ZY_doubleNum = new int[2];
							int ZY_begin = 0;
							int ZY_change = 0;

							while (ZY_begin < ZY_SD_ZJCount)  // 上1主筋，主筋从两边往中间靠
							{
								if (ZY_begin == ZY_SD_ZJCount) break;
								ZY_doubleNum[0] = 0 + ZY_change;
								ZY_doubleNum[1] = ZY_agvNum - 1 - ZY_change;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(ZYS_ZJJDM);//主筋直径
								rodBase.st = (short)ZYS_ZJJStrong;//主筋强度
								rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase.Grid = new short[] { (short)ZY_doubleNum[0], (short)ZY_s };//グリッドの位置
								if (ZY_begin < ZY_SD_ZJCount)
								{
									sidebaseZY.Rod[count1] = rodBase;
									count1++;
									ZY_begin++;
								}
								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(ZYS_ZJJDM);//主筋直径
								rodBase2.st = (short)ZYS_ZJJStrong;//主筋强度
								rodBase2.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase2.Grid = new short[] { (short)ZY_doubleNum[1], (short)ZY_s };//グリッドの位置
								if (ZY_begin < ZY_SD_ZJCount)
								{
									sidebaseZY.Rod[count1] = rodBase2;
									count1++;
									ZY_begin++;
								}
								ZY_change++;
							}


							#endregion

						}
						#endregion

						#region 中央下方主筋 
						for (int ZY_x = 0; ZY_x < ZY_XD_ZJTotalCountList.Length; ZY_x++)
						{
							int ZY_XD_ZJCount = ZY_XD_ZJTotalCountList[ZY_x];
							#region 从左往右依次排的画法
							//for (int y = 0; y < ZY_XD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(ZYX_ZJJDM);
							//    rodBase.st = (short)ZYX_ZJJStrong;
							//    rodBase.cat = RodCategorys.Shita;
							//    rodBase.Grid = new short[] { (short)y, (short)(ZY_SD_ZJTotalCountList.Count() + ZY_XD_ZJTotalCountList.Count() - 1 - ZY_x) };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseZY.Rod[count] = rodBase;
							//    count1++;
							//}
							#endregion

							#region  左右左右的画法
							int[] ZY_doubleNum_up = new int[2];
							int ZY_begin_up = 0;
							int ZY_change_up = 0;
							while (ZY_begin_up < ZY_XD_ZJCount)
							{
								if (ZY_begin_up == ZY_XD_ZJCount) break;

								ZY_doubleNum_up[0] = 0 + ZY_change_up;
								ZY_doubleNum_up[1] = ZY_agvNum - 1 - ZY_change_up;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(ZYX_ZJJDM);
								rodBase.st = (short)ZYX_ZJJStrong;
								rodBase.cat = RodCategorys.Shita;
								rodBase.Grid = new short[] { (short)ZY_doubleNum_up[0], (short)(ZY_SD_ZJTotalCountList.Count() + ZY_XD_ZJTotalCountList.Count() - 1 - ZY_x) };
								if (ZY_begin_up < ZY_XD_ZJCount)
								{
									sidebaseZY.Rod[count1] = rodBase;
									count1++;
									ZY_begin_up++;
								}

								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(ZYX_ZJJDM);
								rodBase2.st = (short)ZYX_ZJJStrong;
								rodBase2.cat = RodCategorys.Shita;
								rodBase2.Grid = new short[] { (short)ZY_doubleNum_up[1], (short)(ZY_SD_ZJTotalCountList.Count() + ZY_XD_ZJTotalCountList.Count() - 1 - ZY_x) };
								if (ZY_begin_up < ZY_XD_ZJCount)
								{
									sidebaseZY.Rod[count1] = rodBase2;
									count1++;
									ZY_begin_up++;
								}
								ZY_change_up++;
							}
							#endregion

						}
						#endregion


						sidebaseZY.BodyWid = new short[] { B_c, D_c };
						sidebaseZY.RodMax = (short)(count1);//筋总数
						sidebaseZY.GridMax = new short[] { (short)(ZY_agvNum), (short)(ZY_SD_ZJTotalCountList.Count() + ZY_XD_ZJTotalCountList.Count()) };//相当于行数和列竖
																																						  //sidebaseZY.HabadomeMax = 1;//肋筋总数                                                                                                                               // sidebaseZY.HabadomeMax = (short)(ZY_LJCount);//肋筋总数
						sidebaseZY.StrDm = 13;
						sidebaseZY.StrPitch = 200;
						sidebaseZY.StrStrong = 1;
						arr.Side[1] = sidebaseZY;
						#endregion


						#region  下端（画法与始端一致）

						//切割字符穿分别给主筋本数左上其余层赋值
						string[] XD_SD_ZJTotalCountListstr = XD_SD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] XD_SD_ZJTotalCountList = Array.ConvertAll<string, int>(XD_SD_ZJTotalCountListstr, s => int.Parse(s));

						//切割字符穿分别给主筋本数左下 其余层赋值
						string[] XD_XD_ZJTotalCountListstr = XD_XD_ZJTotalCount.Split('/');
						//字符串数组转换成数字数组
						int[] XD_XD_ZJTotalCountList = Array.ConvertAll<string, int>(XD_XD_ZJTotalCountListstr, s => int.Parse(s));

						#region 确定列数
						int XD_agvNum;  //固定的水平方向的点个数 
						if (XD_SD_ZJTotalCountList.Max() >= XD_XD_ZJTotalCountList.Max())
						{
							XD_agvNum = XD_SD_ZJTotalCountList.Max();
						}
						else
						{
							XD_agvNum = XD_XD_ZJTotalCountList.Max();
						}
						#endregion

						#region  下端上方主筋
						for (int XD_s = 0; XD_s < XD_SD_ZJTotalCountList.Length; XD_s++)
						{
							int XD_SD_ZJCount = XD_SD_ZJTotalCountList[XD_s];
							#region 从左往右依次画的画法
							//for (int y = 0; y < XD_SD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(XDS_ZJJDM);//主筋直径
							//    rodBase.st = (short)XDS_ZJJStrong;//主筋强度
							//    rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
							//    rodBase.Grid = new short[] { (short)y, (short)XD_s };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseXD.Rod[count2] = rodBase;
							//    count2++;
							//}
							#endregion

							#region 左右左右的画法 
							int[] XD_doubleNum = new int[2];
							int XD_begin = 0;
							int XD_change = 0;

							while (XD_begin < XD_SD_ZJCount)  // 上1主筋，主筋从两边往中间靠
							{
								if (XD_begin == XD_SD_ZJCount) break;
								XD_doubleNum[0] = 0 + XD_change;
								XD_doubleNum[1] = XD_agvNum - 1 - XD_change;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(XDS_ZJJDM);//主筋直径
								rodBase.st = (short)XDS_ZJJStrong;//主筋强度
								rodBase.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase.Grid = new short[] { (short)XD_doubleNum[0], (short)XD_s };//グリッドの位置
								if (XD_begin < XD_SD_ZJCount)
								{
									sidebaseXD.Rod[count2] = rodBase;
									count2++;
									XD_begin++;
								}
								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(XDS_ZJJDM);//主筋直径
								rodBase2.st = (short)XDS_ZJJStrong;//主筋强度
								rodBase2.cat = RodCategorys.Uwa;// 1:上筋 2:下筋 3:腹筋 4:補助筋
								rodBase2.Grid = new short[] { (short)XD_doubleNum[1], (short)XD_s };//グリッドの位置
								if (XD_begin < XD_SD_ZJCount)
								{
									sidebaseXD.Rod[count2] = rodBase2;
									count2++;
									XD_begin++;
								}
								XD_change++;
							}
							#endregion
						}
						#endregion

						#region 下端下方主筋 
						for (int XD_x = 0; XD_x < XD_XD_ZJTotalCountList.Length; XD_x++)
						{
							int XD_XD_ZJCount = XD_XD_ZJTotalCountList[XD_x];
							#region 从左往右依次画的画法
							//for (int y = 0; y < XD_XD_ZJCount; y++)
							//{
							//    SideBase.RodBase rodBase = new SideBase.RodBase();
							//    rodBase.Dm = short.Parse(XDX_ZJJDM);
							//    rodBase.st = (short)XDX_ZJJStrong;
							//    rodBase.cat = RodCategorys.Shita;
							//    rodBase.Grid = new short[] { (short)y, (short)(XD_SD_ZJTotalCountList.Count() + XD_XD_ZJTotalCountList.Count() - 1 - XD_x) };//每个铁筋的位置 第一参数第几列，第二参数第几行
							//    sidebaseXD.Rod[count2] = rodBase;
							//    count2++;
							//}
							#endregion

							#region  左右左右的画法
							int[] XD_doubleNum_up = new int[2];
							int XD_begin_up = 0;
							int XD_change_up = 0;
							while (XD_begin_up < XD_XD_ZJCount)
							{
								if (XD_begin_up == XD_XD_ZJCount) break;

								XD_doubleNum_up[0] = 0 + XD_change_up;
								XD_doubleNum_up[1] = XD_agvNum - 1 - XD_change_up;

								GirList.DataArray.SideBase.RodBase rodBase = new DataArray.SideBase.RodBase();
								rodBase.Dm = short.Parse(XDX_ZJJDM);
								rodBase.st = (short)XDX_ZJJStrong;
								rodBase.cat = RodCategorys.Shita;
								rodBase.Grid = new short[] { (short)XD_doubleNum_up[0], (short)(XD_SD_ZJTotalCountList.Count() + XD_XD_ZJTotalCountList.Count() - 1 - XD_x) };
								if (XD_begin_up < XD_XD_ZJCount)
								{
									sidebaseXD.Rod[count2] = rodBase;
									count2++;
									XD_begin_up++;
								}

								GirList.DataArray.SideBase.RodBase rodBase2 = new DataArray.SideBase.RodBase();
								rodBase2.Dm = short.Parse(XDX_ZJJDM);
								rodBase2.st = (short)XDX_ZJJStrong;
								rodBase2.cat = RodCategorys.Shita;
								rodBase2.Grid = new short[] { (short)XD_doubleNum_up[1], (short)(XD_SD_ZJTotalCountList.Count() + XD_XD_ZJTotalCountList.Count() - 1 - XD_x) };
								if (XD_begin_up < XD_XD_ZJCount)
								{
									sidebaseXD.Rod[count2] = rodBase2;
									count2++;
									XD_begin_up++;
								}
								XD_change_up++;
							}
							#endregion

						}
						#endregion


						sidebaseXD.BodyWid = new short[] { B_e, D_e };
						sidebaseXD.RodMax = (short)(count2);//筋总数
						sidebaseXD.GridMax = new short[] { (short)(XD_agvNum), (short)(XD_SD_ZJTotalCountList.Count() + XD_XD_ZJTotalCountList.Count()) };//相当于行数和列竖
																																						  // sidebaseXD.HabadomeMax = 1;//肋筋总数
						sidebaseXD.StrDm = 13;
						sidebaseXD.StrPitch = 200;
						sidebaseXD.StrStrong = 1;
						arr.Side[2] = sidebaseXD;
						#endregion

						arr.sideorder = new short[] { 10, 1, 11 };//左段   中央   右端
						arr.flor = flor.Substring(0, flor.Length - 1);//层
						arr.name = GirName;
						arr.state = 0;
						arr.LastEditTime = DateTime.Now.ToFileTime().ToString();
						arr.GirType = ReturnGirType(GirName);

						girList.Data.Add(arr);
					}

				}
			}
			catch (Exception ex)
			{
				return false;
			}
			return true;
		}

		/// <summary>
		/// 根据梁符号返回对应的梁类型
		/// </summary>
		/// <param name="GirName">梁符号</param>
		/// <returns></returns>
		public GirTypes ReturnGirType(string girName)
		{
			// 0:大梁 1:小梁 2:キャンティ大梁 3:基礎大梁 4:基礎小梁 5:基礎キャンティ 6:キャンティ小梁 7:基礎キャンティ小梁
			//public enum GirTypes { G = 0, B = 1, CG = 2, FG = 3, FB = 4, FCG = 5, CB = 6, FCB = 7 }
			string[] strGirTypeSf = new string[] { "G", "B", "CG", "FG", "FB", "FCG", "CB", "FCB" };
			string gridType = "";
			for (int i = 0; i < girName.Length; i++)
			{
				string girchar = girName.Substring(0, i + 1);//截取首字符
				if (strGirTypeSf.Contains(girchar))
				{
					gridType = girchar;
					break;
				}
			}

			for (int i = 0; i < strGirTypeSf.Length; i++)
			{
				if (strGirTypeSf[i] == gridType)
				{
					//大梁
					if (i == 0)
					{
						return GirTypes.G;
					}
					//小梁
					else if (i == 1)
					{
						return GirTypes.B;
					}
					//キャンティ大梁
					else if (i == 2)
					{
						return GirTypes.CG;
					}
					//基礎大梁
					else if (i == 3)
					{
						return GirTypes.FG;
					}
					//基礎小梁
					else if (i == 4)
					{
						return GirTypes.FB;
					}
					//基礎キャンティ
					else if (i == 5)
					{
						return GirTypes.FCG;
					}
					//キャンティ小梁
					else if (i == 6)
					{
						return GirTypes.CB;
					}
					// 基礎キャンティ小梁
					else if (i == 7)
					{
						return GirTypes.FCB;
					}
				}
			}
			return GirTypes.G;
		}
	}
}
