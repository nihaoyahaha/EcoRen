using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace DataReadWrite
{
	public class DataRead
	{
		/// <summary>
		/// 読み込み用ストリーム
		/// </summary>
		private System.IO.StreamReader m_reader;

		/// <summary>
		/// 読み込み用ファイルのオープン
		/// </summary>
		/// <param name="filepath"></param>
		/// <returns></returns>
		public bool Open(string filepath)
		{
			if(System.IO.File.Exists(filepath)){
				m_reader = new System.IO.StreamReader(filepath, Encoding.Default);
				return true;
			}
			return false;
		}

		public bool Open(string filepath, string KeyTag)
		{
			if (System.IO.File.Exists(filepath) == false) return false;

			System.IO.StreamReader reader = new System.IO.StreamReader(filepath, Encoding.Default);
			string strAll = reader.ReadToEnd();
			reader.Close();

			string strMatch = String.Format("<{0}>\r\n(.*)</{0}>", KeyTag);

			MatchCollection MC = Regex.Matches(strAll, strMatch, RegexOptions.Singleline);

			if (MC.Count > 0)
			{
				foreach (Match hit in MC)
				{
					string strTarget = hit.Groups[1].Value;

					System.IO.Stream stream = new System.IO.MemoryStream(Encoding.UTF8.GetBytes(strTarget));

					m_reader = new System.IO.StreamReader(stream);

					return true;
				}
			}

			return false;
		}

		/// <summary>
		/// 読み込み用ファイルのクローズ
		/// </summary>
		/// <returns></returns>
		public void Close()
		{
			m_reader.Close();
			m_reader.Dispose();
		}


		/// <summary>
		/// データの読み込み
		/// </summary>
		/// <param name="name">変数名</param>
		/// <param name="s_string">文字列</param>
		/// <param name="num">整数</param>
		/// <param name="fnum">浮動小数点</param>
		/// <returns></returns>
		public bool dRead(out string name, out string s_string, out int num, out float fnum)
		{
			char c;
			string str = ""; int mode = 0, type = 0;
			name = ""; s_string = ""; num = 0; fnum = 0.0F;
			bool flg;
			flg = false;
			while (m_reader.Peek() != -1)
			{
				c = (char)m_reader.Read();
				if (mode != 0)
				{ //文字列をためる処理
					if (c == '>' || c == ']')
					{
						if (c == '>')
						{
							//strcpy_s(name,str);
							name = str;
							mode = 0;
						}
						if (c == ']')
						{
							if (type == 0)
							{
								flg = true;
								s_string = str; break;
							}
							if (type == 1)
							{
								flg = true;
								int.TryParse(str, out num); break;
							}
							if (type == 2)
							{
								flg = true;
								float.TryParse(str, out fnum); break;
							}
						}
					}
					else
					{ //文字列をためる	
						if (c != ' ') str += c;
					}
				}
				else
				{
					//if(__isascii(c) == FALSE){ getc(m_fp); continue; }
					if (c == '<')
					{ //名前の入力処理の始まり
						mode = 1; str = "";
					}
					if (c == '[')
					{ //値の入力処理の始まり
						mode = 2; str = "";
					}
					if (c == 's') type = 0; //文字列
					if (c == 'n') type = 1; //数値
					if (c == 'f') type = 2; //浮動小数点
				}
			}
			return flg;
		}


		/// <summary>
		/// データの読み込み
		/// </summary>
		/// <param name="name">変数名</param>
		/// <param name="s_string">文字列</param>
		/// <param name="num">整数</param>
		/// <param name="fnum">浮動小数点</param>
		/// <returns></returns>
		public bool dRead(out string name, out string s_string, out int num, out double fnum)
		{
			char c;
			string str = ""; int mode = 0, type = 0;
			name = ""; s_string = ""; num = 0; fnum = 0.0F;
			bool flg;
			flg = false;
			while (m_reader.Peek() != -1)
			{
				c = (char)m_reader.Read();
				if (mode != 0)
				{ //文字列をためる処理
					if (c == '>' || c == ']')
					{
						if (c == '>')
						{
							//strcpy_s(name,str);
							name = str;
							mode = 0;
						}
						if (c == ']')
						{
							if (type == 0)
							{
								flg = true;
								s_string = str; break;
							}
							if (type == 1)
							{
								flg = true;
								int.TryParse(str, out num); break;
							}
							if (type == 2)
							{
								flg = true;
								double.TryParse(str, out fnum); break;
							}
						}
					}
					else
					{ //文字列をためる	
						if (c != ' ') str += c;
					}
				}
				else
				{
					//if(__isascii(c) == FALSE){ getc(m_fp); continue; }
					if (c == '<')
					{ //名前の入力処理の始まり
						mode = 1; str = "";
					}
					if (c == '[')
					{ //値の入力処理の始まり
						mode = 2; str = "";
					}
					if (c == 's') type = 0; //文字列
					if (c == 'n') type = 1; //数値
					if (c == 'f') type = 2; //浮動小数点
				}
			}
			return flg;
		}
	
	}
}
