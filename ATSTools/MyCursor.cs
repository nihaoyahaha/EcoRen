using System;
using System.Collections.Generic;

using System.Text;
using System.IO;
using System.Resources;
using ATSCommon;

namespace ATSTools
{
	public class MyCursor
	{


		/// <summary>
		/// 振り分けカーソルのメモリストリームを返す
		/// </summary>
		/// <returns>メモリストリームのリスト</returns>
		public List<MemoryStream> GetCursor_NewDiv()
		{
			List<MemoryStream> Data = new List<MemoryStream>();

			Data.Add(new MemoryStream(Properties.Resources.cur_new_div_xy));

			Data.Add(new MemoryStream(Properties.Resources.cur_new_div_1));
			Data.Add(new MemoryStream(Properties.Resources.cur_new_div_2));
			Data.Add(new MemoryStream(Properties.Resources.cur_new_div_3));
			Data.Add(new MemoryStream(Properties.Resources.cur_new_div_4));
			Data.Add(new MemoryStream(Properties.Resources.cur_new_div_5));
			Data.Add(new MemoryStream(Properties.Resources.cur_new_div_6));
			Data.Add(new MemoryStream(Properties.Resources.cur_new_div_7));
			Data.Add(new MemoryStream(Properties.Resources.cur_new_div_8));
			Data.Add(new MemoryStream(Properties.Resources.cur_new_div_9));

			return Data;
		}
		
		public List<MemoryStream> GetCursor_NewDiv(int Dir)
		{
			List<MemoryStream> Data = new List<MemoryStream>();

			if (Dir == c.X)
			{
				Data.Add(new MemoryStream(Properties.Resources.cur_new_div_y1));
				Data.Add(new MemoryStream(Properties.Resources.cur_new_div_y2));
				Data.Add(new MemoryStream(Properties.Resources.cur_new_div_y3));
			}
			else
			{
				Data.Add(new MemoryStream(Properties.Resources.cur_new_div_x1));
				Data.Add(new MemoryStream(Properties.Resources.cur_new_div_x2));
				Data.Add(new MemoryStream(Properties.Resources.cur_new_div_x3));
			}

			return Data;
		}

		public List<MemoryStream> GetCursor_Divide(int Dir)
		{
			List<MemoryStream> Data = new List<MemoryStream>();
			if (Dir == c.X)
			{
				Data.Add(new MemoryStream(Properties.Resources.cur_div_x0));
				Data.Add(new MemoryStream(Properties.Resources.cur_div_x1));
				Data.Add(new MemoryStream(Properties.Resources.cur_div_x2));
				Data.Add(new MemoryStream(Properties.Resources.cur_div_x3));
			}
			if (Dir == c.Y)
			{
				Data.Add(new MemoryStream(Properties.Resources.cur_div_y0));
				Data.Add(new MemoryStream(Properties.Resources.cur_div_y1));
				Data.Add(new MemoryStream(Properties.Resources.cur_div_y2));
				Data.Add(new MemoryStream(Properties.Resources.cur_div_y3));
			}

			return Data;
		}

		public List<MemoryStream> GetCursor_CantyDivide(int div)
		{
			List<MemoryStream> Data = new List<MemoryStream>();
			if (div == c.START)
			{
				Data.Add(new MemoryStream(Properties.Resources.CantyDiv_Start0));
				Data.Add(new MemoryStream(Properties.Resources.CantyDiv_Start1));
			}
			if (div == c.END)
			{
				Data.Add(new MemoryStream(Properties.Resources.CantyDiv_End0));
				Data.Add(new MemoryStream(Properties.Resources.CantyDiv_End1));
			}

			return Data;
		}

		/// <summary>
		/// 新規振り分けカーソル
		/// </summary>
		/// <returns></returns>
		public MemoryStream GetDivideCursor()
		{
			return new MemoryStream(Properties.Resources.cursor_d);
		}

		/// <summary>
		/// 振り分け修正用カーソル
		/// </summary>
		/// <returns></returns>
		public MemoryStream GetModifyDivideCursor()
		{
			return new MemoryStream(Properties.Resources.cur_modify_div);
		}

		public MemoryStream GetModifyGirDivideCursor()
		{
			return new MemoryStream(Properties.Resources.cur_modify_gir_div);
		}

		/// <summary>
		/// 削除用カーソル
		/// </summary>
		/// <returns></returns>
		public MemoryStream GetDeleteCursor()
		{
			return new MemoryStream(Properties.Resources.cur_delete_div);
		}

		/// <summary>
		/// 継手カーソル
		/// </summary>
		/// <returns></returns>
		public MemoryStream GetJointCursor()
		{
			return new MemoryStream(Properties.Resources.cursor_joint);
		}

		public MemoryStream GetCopyCursor()
		{
			return new MemoryStream(Properties.Resources.CopyCur);
		}

		public MemoryStream GetTargetCursor()
		{
			return new MemoryStream(Properties.Resources.cursor_target);
		}
	}
}
