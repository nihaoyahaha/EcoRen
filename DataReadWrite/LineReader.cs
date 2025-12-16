using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;

using System.IO;

namespace DataReadWrite
{
	public class LineReader
	{
		private Stream _stream;

		/////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// ファイルをオープンする
		/// </summary>
		/// <param name="Filename"></param>
		/// <returns></returns>
		public bool OpenFile(string Filename)
		{
			try
			{
				_stream = new FileStream(Filename, FileMode.Open, FileAccess.Read);
				_stream.Seek(0, SeekOrigin.Begin);
			}
			catch (Exception ex)
			{
				MessageBox.Show(ex.Message, "MyReader", MessageBoxButtons.OK, MessageBoxIcon.Warning);
				return false;
			}
			return true;
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// ファイルを閉じる
		/// </summary>
		/// <returns></returns>
		public bool CloseFile()
		{
			try
			{
				_stream.Close();
				_stream.Dispose();
			}
			catch (Exception ex)
			{
				MessageBox.Show(ex.Message, "MyReader", MessageBoxButtons.OK, MessageBoxIcon.Warning);
				return false;
			}
			return true;
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 一行読み込む
		/// </summary>
		/// <returns></returns>
		public string ReadLine()
		{
			long start = _stream.Position;

			while (_stream.ReadByte() != 0x0a)
			{
				if (_stream.Position >= _stream.Length) break;
			}
			long end = _stream.Position;

			_stream.Seek(start, SeekOrigin.Begin);
			int size = (int)(end - start);
			byte[] data = new byte[size];
			_stream.Read(data, 0, size);
			Encoding en = Encoding.Default;
			return en.GetString(data, 0, size);
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// 進行状態をパーセントで返す
		/// </summary>
		/// <returns></returns>
		public int GetProgressPercent()
		{
			return (int)(_stream.Position / (double)_stream.Length * 100 + 0.5);
		}

		///////////////////////////////////////////////////////////////////////////////////////////////////////
		/// <summary>
		/// ファイルがまだ読み込み可能か
		/// </summary>
		/// <returns></returns>
		public bool IsNotEof()
		{
			return _stream.Position < _stream.Length;
		}

	}

}
