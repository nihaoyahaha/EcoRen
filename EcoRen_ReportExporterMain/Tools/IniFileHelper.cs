using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using EcoReport;

namespace EcoRen_ReportExporterMain
{
	public static class IniFileHelper
	{
		/// <summary>
		/// INIファイルから文字列を読み込む
		/// </summary>
		/// <param name="app">ノード名</param>
		/// <param name="key">キー名</param>
		/// <param name="def">デフォルト値</param>
		/// <param name="result">読み込んだ値を出力</param>
		/// <param name="filename">INIファイル完全パス</param>
		/// <returns>読み込まれた文字数</returns>
		public static int GetIniFileString(string app, string key, string def, out string result, string filename)
		{
			result = def;
			if (string.IsNullOrEmpty(filename) || !File.Exists(filename))
				return def?.Length ?? 0;

			try
			{
				string[] lines = File.ReadAllLines(filename, Encoding.Default);
				bool inTargetSection = false;

				foreach (string line in lines)
				{
					string trimLine = line.Trim();

					if (string.IsNullOrEmpty(trimLine) || trimLine.StartsWith(";") || trimLine.StartsWith("#"))
						continue;

					if (trimLine.StartsWith("[") && trimLine.EndsWith("]"))
					{
						string sectionName = trimLine.Substring(1, trimLine.Length - 2).Trim();
						inTargetSection = string.Equals(sectionName, app, StringComparison.OrdinalIgnoreCase);
					}
					else if (inTargetSection && trimLine.Contains("="))
					{
						int eqIndex = trimLine.IndexOf('=');
						string currentKey = trimLine.Substring(0, eqIndex).Trim();
						string currentValue = eqIndex + 1 < trimLine.Length ? trimLine.Substring(eqIndex + 1).Trim() : "";

						if (currentValue.Length >= 2 && currentValue.StartsWith("\"") && currentValue.EndsWith("\""))
							currentValue = currentValue.Substring(1, currentValue.Length - 2);

						if (string.Equals(currentKey, key, StringComparison.OrdinalIgnoreCase))
						{
							result = currentValue;
							return result.Length;
						}
					}
				}
				return def?.Length ?? 0;
			}
			catch(Exception ex)
			{
				GlobalLog.Error(ex.ToString());
				result = def;
				return def?.Length ?? 0;
			}
		}

		/// <summary>
		/// INIファイルへの文字列の書き込み
		/// </summary>
		/// <param name="app">ノード名</param>
		/// <param name="key">キー名</param>
		/// <param name="result">読み込んだ値を出力</param>
		/// <param name="filename">INIファイル完全パス</param>
		/// <returns>成功：1、失敗：0</returns>
		public static int SetIniFileString(string app, string key, string result, string filename)
		{
			if (string.IsNullOrEmpty(filename) || string.IsNullOrEmpty(app) || string.IsNullOrEmpty(key))
				return 0;

			try
			{
				var lines = new List<string>();
				bool fileExists = File.Exists(filename);
				bool sectionFound = false;
				bool keyFound = false;
				int insertIndex = 0;

				if (fileExists)
				{
					lines.AddRange(File.ReadAllLines(filename, Encoding.UTF8));
					bool inSection = false;

					for (int i = 0; i < lines.Count; i++)
					{
						string trimLine = lines[i].Trim();

						if (trimLine.StartsWith("[") && trimLine.EndsWith("]"))
						{
							string sec = trimLine.Substring(1, trimLine.Length - 2).Trim();
							inSection = string.Equals(sec, app, StringComparison.OrdinalIgnoreCase);
							if (inSection)
							{
								sectionFound = true;
								insertIndex = i + 1;
							}
						}
						else if (inSection && trimLine.Contains("="))
						{
							string k = trimLine.Substring(0, trimLine.IndexOf('=')).Trim();
							if (string.Equals(k, key, StringComparison.OrdinalIgnoreCase))
							{
								lines[i] = $"{key}={result}";
								keyFound = true;
								break;
							}
						}
					}
				}

				if (!sectionFound)
				{
					if (lines.Count > 0)
						lines.Add("");
					lines.Add($"[{app}]");
					insertIndex = lines.Count;
				}

				if (!keyFound)
				{
					lines.Insert(insertIndex, $"{key}={result}");
				}

				string dir = Path.GetDirectoryName(filename);
				if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
					Directory.CreateDirectory(dir);

				File.WriteAllLines(filename, lines, Encoding.UTF8);
				return 1;
			}
			catch(Exception ex)
			{
				GlobalLog.Error(ex.ToString());
				return 0; 
			}
		}
	}
}
