using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using EcoReport;

namespace EcoRen_ReportExporterMain
{
	public static class CsvExporter
	{
		/// <summary>
		/// csvファイルのエクスポート
		/// </summary>
		/// <typeparam name="T">データオブジェクト</typeparam>
		/// <param name="filePath">ファイルパス</param>
		/// <param name="data">パスを保存</param>
		/// <param name="headers">列ヘッダー配列</param>
		/// <param name="rowSelector">Tからフィールド値を抽出する関数</param>
		/// <param name="fileTitle">ファイルタイトル（nullまたは空の文字列である最初の行に書き込まれます）</param>
		public static bool SaveToCsvWithFileTitle<T>(string filePath, List<T> data, string[] headers, Func<T, object[]> rowSelector, string fileTitle = "")
		{
			try
			{
				if (string.IsNullOrWhiteSpace(filePath))
				{
					GlobalLog.Warning("ファイルパスが空で、csvファイルのエクスポートに失敗しました！");
					return false;
				}
				if (headers == null || headers.Length == 0)
				{
					GlobalLog.Warning("csvファイルのタイトル列を空白にすることはできません！");
					return false;
				}
				if (rowSelector == null)
				{
					GlobalLog.Warning("フィールド値抽出関数を空にすることはできません！");
					return false;
				}

				using (var writer = new StreamWriter(filePath, false, new UTF8Encoding(true)))
				{
					//ファイルタイトルの書き込み
					if (!string.IsNullOrEmpty(fileTitle))
					{
						string title = fileTitle.Replace("\r", "").Replace("\n", " ");
						writer.WriteLine(title);
					}

					//列見出しの書き込み
					writer.WriteLine(JoinCsvLine(headers));

					//データ行の書き込み
					foreach (var item in data)
					{
						//カスタムオブジェクトフォーマットの使用
						var values = rowSelector(item);
						if (values.Length != headers.Length)
						{
							GlobalLog.Warning($"rowSelectorが返したフィールドの数{values.Length}はheadersの数{headers.Length}と一致しない");
							return false;
						}
						writer.WriteLine(JoinCsvLine(values));
					}
				}
				GlobalLog.Information($"csvファイルのエクスポートに成功しました！path:{filePath}");
				return true;
			}
			catch (Exception ex)
			{
				GlobalLog.Error($"csvファイルのエクスポートに失敗しました！{ex.ToString()}");
				return false;
			}
		}

		/// <summary>
		/// CSVファイルからデータを読み出してList<T>に変換する
		/// </summary>
		/// <typeparam name="T">データオブジェクト</typeparam>
		/// <param name="filePath">ファイルパス</param>
		/// <param name="rowParser">string[]をTに解析する関数</param>
		/// <param name="title">csvファイルタイトル</para>
		/// <param name="hasFileTitle">ファイルヘッダー行を含めるかどうか</param>
		/// <param name="hasHeader">列標題列を含むかどうか</param>
		/// <returns>解析後のオブジェクトのリスト</returns>
		public static List<T> LoadFromCsv<T>(string filePath, Func<string[], T> rowParser,ref string[] title ,bool hasFileTitle = false, bool hasHeader = true)
		{
			try
			{
				if (string.IsNullOrWhiteSpace(filePath))
				{
					GlobalLog.Warning("csvファイル解析,ファイルパスを空にすることはできません!");
					return null;
				}
				if (!File.Exists(filePath))
				{
					GlobalLog.Warning($"csvファイル解析,ファイルパスは存在しません!path:{filePath}");
					return null;
				}
				if (rowParser == null)
				{
					GlobalLog.Warning("解析関数を空にすることはできません!");
					return null;
				}

				title =new [] {"","" };
				var result = new List<T>();
				var lines = ReadCsvLines(filePath);

				using (var enumerator = lines.GetEnumerator())
				{
					// ファイルタイトル行をスキップ
					if (hasFileTitle)
					{
						if (enumerator.MoveNext())
						{
							title = enumerator.Current;
						}
						else
						{
							return result;
						}
					}

					// 列標題行のスキップ
					if (hasHeader)
					{
						if (!enumerator.MoveNext()) return result;
					}

					// データ行の解析
					while (enumerator.MoveNext())
					{
						var fields = enumerator.Current;
						if (fields == null || fields.Length == 0) continue;

						try
						{
							var item = rowParser(fields);
							if (item != null)
								result.Add(item);
						}
						catch (Exception ex)
						{
							GlobalLog.Error($"CSV行の解析に失敗しました: [{string.Join(",", fields)}]", ex);
							return null;
						}
					}
				}
				GlobalLog.Information($"csvファイル解析に成功！path:{filePath}");
				return result;
			}
			catch (Exception ex)
			{
				GlobalLog.Error($"csvファイル解析に失敗しました！{ex.ToString()}");
				return null;
			}
		}

		private static IEnumerable<string[]> ReadCsvLines(string filePath)
		{
			var encoding = Encoding.UTF8;
			using (var reader = new StreamReader(filePath, encoding, detectEncodingFromByteOrderMarks: true))
			{
				var currentLine = new List<string>();
				var inQuotes = false;
				var field = new StringBuilder();

				string line;
				while ((line = reader.ReadLine()) != null)
				{
					for (int i = 0; i < line.Length; i++)
					{
						char c = line[i];

						if (c == '"')
						{
							if (inQuotes)
							{
								if (i + 1 < line.Length && line[i + 1] == '"')
								{
									field.Append('"');
									i++;
								}
								else
								{
									inQuotes = false;
								}
							}
							else
							{
								inQuotes = true;
							}
						}
						else if (c == ',' && !inQuotes)
						{
							currentLine.Add(field.ToString());
							field.Clear();
						}
						else
						{
							field.Append(c);
						}
					}

					currentLine.Add(field.ToString());
					field.Clear();

					if (!inQuotes)
					{
						yield return currentLine.ToArray();
						currentLine.Clear();
					}
				}

				if (currentLine.Count > 0)
				{
					yield return currentLine.ToArray();
				}
			}
		}

		private static string JoinCsvLine(object[] values)
		{
			return string.Join(",", values.Select(EscapeCsvField));
		}

		private static string EscapeCsvField(object value)
		{
			if (value == null)
				return string.Empty;

			string field = value.ToString() ?? string.Empty;

			if (field.Contains(',') ||
				field.Contains('\n') ||
				field.Contains('\r') ||
				field.Contains('"') ||
				field.StartsWith(" ") ||
				field.EndsWith(" "))
			{
				field = field.Replace("\"", "\"\"");
				return $"\"{field}\"";
			}
			return field;
		}
	}
}
