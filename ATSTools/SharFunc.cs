using System;
using System.Collections.Generic;

using System.Text;
using System.Runtime.InteropServices;
using ATSCommon;

namespace ATSTools
{
	public class SharFunc
	{
		[DllImport("User32.dll", EntryPoint = "SendMessage")]
		public static extern Int32 SendMessage(Int32 hWnd, Int32 Msg,
		   Int32 wParam, Int32 lParam);


		[DllImport("Kernel32.dll", EntryPoint = "GetPrivateProfileString")]
		public static extern Int32 GetPrivateProfileString(string lpAppName, string lpKeyName, string lpDefault, StringBuilder lpReturnedString, uint nSize, string lpFileName);

		[DllImport("Kernel32.dll", EntryPoint = "WritePrivateProfileString")]
		public static extern Int32 WritePrivateProfileString(string lpAppName, string lpKeyName, string lpString, string lpFilename);


		/// <summary>
		/// メッセージを送信する
		/// </summary>
		/// <param name="hWnd">送信するウィンドウのハンドル</param>
		/// <param name="Msg">メッセージ番号</param>
		/// <param name="wParam">パラメータ</param>
		/// <param name="lParam">パラメータ</param>
		/// <returns>メッセージ送信結果</returns>
		public int SFSendMessage(Int32 hWnd, Int32 Msg, Int32 wParam, Int32 lParam)
		{
			return SendMessage(hWnd, Msg, wParam, lParam);
		}

		/// <summary>
		/// iniファイルを読み込む
		/// </summary>
		/// <param name="app">セクション</param>
		/// <param name="key">キー</param>
		/// <param name="def">デフォルトの値</param>
		/// <param name="result">得られる文字列</param>
		/// <param name="filename">iniファイルのパス</param>
		/// <returns>実行結果</returns>
		public int SFGetIniFileString(string app, string key, string def, out string result, string filename)
		{
			StringBuilder str = new StringBuilder(1024);
			int rtn = GetPrivateProfileString(app, key, def, str, (uint)str.Capacity, filename);
			result = str.ToString();
			return rtn;
		}

		/// <summary>
		/// iniファイルを書き出す
		/// </summary>
		/// <param name="app">セクション</param>
		/// <param name="key">キー</param>
		/// <param name="result">書き出す値</param>
		/// <param name="filename">iniファイルのパス</param>
		/// <returns>実行結果</returns>
		public int SFSetIniFileString(string app, string key, string result, string filename)
		{
			int rtn = WritePrivateProfileString(app, key, result, filename);

			return rtn;
		}
	}
}
