using System;
using System.Collections.Generic;

using System.Text;
using System.IO;
using System.Resources;
using System.Drawing;
using ATSCommon;

namespace ATSTools
{
	public class MyIcon
	{
		public Icon GetIcon_InputDevice(int type)
		{
			switch(type){			
				case 0:
					return Properties.Resources.icon_mouse_l;
				case 1:
					return Properties.Resources.icon_mouse_j;
				case 2:
					return Properties.Resources.icon_mouse_r;
				case 3:
					return Properties.Resources.icon_key;
				case 4:
					return Properties.Resources.icon_mouse2_l;
				case 5:
					return Properties.Resources.icon_mouse2_r;
			}
			return null;
		}

		public Icon GetIcon_Etc(int type)
		{
			switch (type)
			{
				case 0:
					return Properties.Resources.Icon_Scissors;
			}
			return null;
		}

		public Bitmap GetIcon_TeityakuType(int type, bool reverse)
		{
			Bitmap bitmap;
			Icon icon;
			switch (type)
			{
				default:
				case 0: icon = Properties.Resources.ico00000; break;
				case 1: icon = Properties.Resources.ico00001; break;
				case 2: icon = Properties.Resources.ico00002; break;
				case 3: icon = Properties.Resources.ico00003; break;
				case 4: icon = Properties.Resources.ico00004; break;
				case 5: icon = Properties.Resources.ico00005; break;
				case 6: icon = Properties.Resources.ico00006; break;
				case 7: icon = Properties.Resources.ico00007; break;
				case 8: icon = Properties.Resources.ico00008; break;
				case 9: icon = Properties.Resources.ico00009; break;
				case 10:
					if (reverse) icon= Properties.Resources.ico00010r;
					else icon = Properties.Resources.ico00010;
					break;
				case 11: icon = Properties.Resources.ico00011; break;
				case 12: icon = Properties.Resources.ico00012; break;
				case 13: icon = Properties.Resources.ico00013; break;
				case 14:
					if (reverse) icon= Properties.Resources.ico00014r;
					else icon = Properties.Resources.ico00014;
					break;
				case 15: icon = Properties.Resources.ico00015; break;
			}
			bitmap=icon.ToBitmap();

			if(reverse && type!=10 && type!=14) bitmap.RotateFlip(RotateFlipType.RotateNoneFlipX);

			return bitmap;
		}

		public Bitmap GetIcon_Yori(int type)
		{
			Icon icon;
			Bitmap bitmap;

			switch (type)
			{
				case 1:
				case 3:
				case 7:
				case 9:
					icon = Properties.Resources.Icon_Yori1; break;
				case 2:
				case 4:
				case 6:
				case 8:
					icon = Properties.Resources.Icon_Yori2; break;
				default:
				case 5:
					icon = Properties.Resources.Icon_Yori5; break;
			}
			bitmap = icon.ToBitmap();

			if (type == 3) bitmap.RotateFlip(RotateFlipType.Rotate270FlipNone);
			if (type == 7) bitmap.RotateFlip(RotateFlipType.Rotate90FlipNone);
			if (type == 9) bitmap.RotateFlip(RotateFlipType.Rotate180FlipNone);
			if (type == 4) bitmap.RotateFlip(RotateFlipType.Rotate90FlipNone);
			if (type == 6) bitmap.RotateFlip(RotateFlipType.Rotate270FlipNone);
			if (type == 8) bitmap.RotateFlip(RotateFlipType.Rotate180FlipNone);

			return bitmap;
		}

		/// <summary>
		/// ATSスモールアイコン
		/// </summary>
		/// <returns></returns>
		public Icon GetIcon_AtsSmall()
		{
			return Properties.Resources.AtsSmal;
		}

		public Icon GetIcon_Zoom()
		{
			return Properties.Resources.ZoomIcon;
		}

		public Icon GetIcon_Erase()
		{
			return Properties.Resources.icon_erase;
		}

		public Icon GetIcon_EditPaper()
		{
			return Properties.Resources.EditPaper;
		}

		public Icon GetIcon_BadLink()
		{
			return Properties.Resources.Icon_BadLink;
		}

		public Icon GetIcon_Config()
		{
			return Properties.Resources.icon_config;
		}

		public Icon GetIcon_Plus()
		{
			return Properties.Resources.icon_Plus;
		}

		public Icon GetIcon_CountUpDown(int type)
		{
			if (type == 0) return Properties.Resources.Icon_CountUp;
			else return Properties.Resources.Icon_CountDown;
		}
	}
}
