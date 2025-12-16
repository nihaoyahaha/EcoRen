using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace DataReadWrite
{
	public class DataWrite
	{
		/// <summary>
		/// 書き出し用のストリーム
		/// </summary>
		private System.IO.StreamWriter m_writer;

		/// <summary>
		/// 書き出し用のファイルのオープン
		/// </summary>
		public bool Open(string filepath)
		{
			try
			{
				m_writer = new System.IO.StreamWriter(filepath, false, Encoding.Default);
			}
			catch (Exception)
			{
				return false;
			}
			return true;
		}

		/// <summary>
		/// 追加書き出し用ファイルオープン
		/// </summary>
		/// <param name="filepath"></param>
		/// <returns></returns>
		public bool ApendOpen(string filepath)
		{
			try
			{
				//ファイルが存在する場合は追加、存在しない場合は新規で開く
				bool flg = System.IO.File.Exists(filepath);
				m_writer = new System.IO.StreamWriter(filepath, flg, Encoding.Default);
			}
			catch (Exception)
			{
				return false;
			}
			return true;
		}


		/// <summary>
		/// 書き出し用のファイルのクローズ
		/// </summary>
		public void Close()
		{
			m_writer.Close();
			m_writer.Dispose();
		}

		/// <summary>
		/// 文字列の書き出し
		/// </summary>
		public void dString(string str)
		{
			m_writer.Write(str);
		}

		/// <summary>
		/// 改行
		/// </summary>
		public void dEnter()
		{
			m_writer.Write(Environment.NewLine);
		}

		/// <summary>
		/// 整数の書き出し
		/// </summary>
		public void dWrite(string name, int num, int wid)
		{
			string format;
			string str;
			format=System.String.Format("<{{0}}>n[{{1,{0}}}]:",wid);
			str=System.String.Format(format,name,num);
			m_writer.Write(str);
		}

		/// <summary>
		/// フラグの書き出し
		/// </summary>
		public void dWrite(string name, bool flg, int wid)
		{
			string format;
			string str;
			format = System.String.Format("<{{0}}>n[{{1,{0}}}]:", wid);
			str = System.String.Format(format, name, flg ? 1 : 0);
			m_writer.Write(str);
		}


		/// <summary>
		/// 浮動小数点の書き出し
		/// </summary>
		public void dWrite(string name, float fnum, int wid)
		{
			string format;
			string str;
			format = System.String.Format("<{{0}}>f[{{1,{0}:F6}}]:", wid);
			str = System.String.Format(format, name, fnum);
			m_writer.Write(str);
		}

		/// <summary>
		/// 浮動小数点(double)の書き出し
		/// </summary>
		public void dWrite(string name, double fnum, int wid)
		{
			string format;
			string str;
			format = System.String.Format("<{{0}}>f[{{1,{0}:F6}}]:", wid);
			str = System.String.Format(format, name, fnum);
			m_writer.Write(str);
		}


		/// <summary>
		/// 文字列変数の書き出し
		/// </summary>
		public void dWrite(string name, string s_string, int wid)
		{
			string format;
			string str;
			format = System.String.Format("<{{0}}>s[{{1,-{0}}}]:", wid);
			str = System.String.Format(format, name, s_string);
			m_writer.Write(str);
		}

	}
}
