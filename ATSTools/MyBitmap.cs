using System;
using System.Collections.Generic;

using System.Text;
using System.Drawing;
using System.Resources;
using ATSCommon;

namespace ATSTools
{
	public class MyBitmap
	{
		public enum Bmp { Save, Close, SaveDialog, CloseDialog, OK, SaveExit, BadLink, WarningSmall, OkSmall, Undo, Next, Return, Folder, BackFolder, Cross };

		public Bitmap GetBitmap(Bmp BmpType )
		{
			Bitmap bmp;
			switch (BmpType)
			{
				default:
				case Bmp.SaveDialog:
					bmp=Properties.Resources.SaveDialog;
					bmp.MakeTransparent(Color.Yellow);
					break;
				case Bmp.CloseDialog:
					bmp = Properties.Resources.ImageCloseDialog;
					bmp.MakeTransparent(Color.White);
					break;
				case Bmp.Close:
					bmp = Properties.Resources.Close;
					break;
				case Bmp.OK:
					bmp = Properties.Resources.ImageOk;
					break;
				case Bmp.Save:
					bmp = Properties.Resources.Save;
					break;
				case Bmp.SaveExit:
					bmp = Properties.Resources.SaveExit;
					bmp.MakeTransparent(Color.Yellow);
					break;
				case Bmp.BadLink:
					bmp = Properties.Resources.Image_BadLink;
					break;
				case Bmp.WarningSmall:
					bmp = Properties.Resources.Image_WarningSmall;
					bmp.MakeTransparent(Color.Red);
					break;
				case Bmp.OkSmall:
					bmp = Properties.Resources.Image_OkSmall;
					bmp.MakeTransparent(Color.Red);
					break;
				case Bmp.Undo:
					bmp = Properties.Resources.ImageUndo;
					bmp.MakeTransparent(Color.White);
					break;
				case Bmp.Next:
					bmp = Properties.Resources.Next;
					bmp.MakeTransparent(Color.White);
					break;
				case Bmp.Return:
					bmp = Properties.Resources.Return;
					bmp.MakeTransparent(Color.White);
					break;
				case Bmp.Folder:
					bmp = Properties.Resources.Folder;
					bmp.MakeTransparent(Color.Red);
					break;
				case Bmp.BackFolder:
					bmp = Properties.Resources.BackFolder;
					bmp.MakeTransparent(Color.Red);
					break;
				case Bmp.Cross:
					bmp = Properties.Resources.Image_Closs;
					bmp.MakeTransparent(Color.White);
					break;
			}
			return bmp;
		}
	}
}
