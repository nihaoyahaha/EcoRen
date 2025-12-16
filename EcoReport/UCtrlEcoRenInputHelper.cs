using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using EcoRenDatas;
using System.Reflection;

namespace EcoReport
{
	public static class UCtrlEcoRenInputHelper
	{
		/// <summary>
		/// 指定したオブジェクトのプライベートフィールド値を取得する（継承チェーンをサポート）
		/// </summary>
		/// <param name="obj">目标对象实例</param>
		/// <param name="fieldName">ターゲットオブジェクトインスタンス</param>
		/// <returns>フィールドの値、見つからない場合はnullを返す</returns>
		public static object GetPrivateFieldValue(object obj, string fieldName)
		{
			if (obj == null)
				throw new ArgumentNullException(nameof(obj));
			if (string.IsNullOrEmpty(fieldName))
				throw new ArgumentException("フィールド名を空白にすることはできません", nameof(fieldName));

			Type type = obj.GetType();
			FieldInfo field = null;

			while (type != null)
			{
				field = type.GetField(fieldName,
					BindingFlags.NonPublic |
					BindingFlags.Instance |
					BindingFlags.Public);

				if (field != null)
					break;

				type = type.BaseType;
			}

			if (field == null)
				throw new InvalidOperationException($"タイプ {obj.GetType()} その基底クラスにフィールドが見つかりませんでした '{fieldName}'。");

			return field.GetValue(obj);
		}

		/// <summary>
		/// 指定したオブジェクトの専用フィールド値の設定
		/// </summary>
		/// <param name="obj">目标对象实例</param>
		/// <param name="fieldName">ターゲットオブジェクトインスタンス</param>
		/// <param name="value">フィールド値</param>
		public static void SetPrivateFieldValue(object obj, string fieldName, object value)
		{
			if (obj == null)
				throw new ArgumentNullException(nameof(obj));
			if (string.IsNullOrEmpty(fieldName))
				throw new ArgumentException("フィールド名を空白にすることはできません", nameof(fieldName));

			Type type = obj.GetType();
			FieldInfo field = null;

			while (type != null)
			{
				field = type.GetField(fieldName,
					BindingFlags.NonPublic |
					BindingFlags.Instance |
					BindingFlags.Public);

				if (field != null)
					break;

				type = type.BaseType;
			}

			if (field == null)
				throw new InvalidOperationException($"タイプ {obj.GetType()} およびその基底クラスにフィールド '{fieldName}' が見つかりません。");

			// 检查赋值兼容性（可选）
			if (value != null && !field.FieldType.IsAssignableFrom(value.GetType()))
				throw new ArgumentException($"値の型 {value.GetType()} はフィールド {fieldName} の型 {field.FieldType} と互換性がありません。");

			field.SetValue(obj, value);
		}

		/// <summary>
		/// 反射取得UCtrl_EcoRenInputコントロール_CEcoRenフィールドの値
		/// </summary>
		/// <param name="obj"></param>
		/// <param name="fieldName"></param>
		/// <returns></returns>
		public static List<EcoRenOriginal> ConvertToEcoRenOriginal(List<EcoRenInput> ecoRenInputs)
		{
			if (ecoRenInputs == null || ecoRenInputs.Count == 0) return new List<EcoRenOriginal>();
			List<EcoRenOriginal> list = new List<EcoRenOriginal>();
			foreach (var item in ecoRenInputs)
			{
				var ecoRenOriginal = new EcoRenOriginal()
				{
					StrFloor = item.strFloor,
					StrListName = item.strListName,
					BodyWidth = item.BodyWidth,
					BodyHeight = item.BodyHeight,
					Fc = item.Fc,
					Kaburi = item.Kaburi,
					MainDm = item.mainDm.ToString(),
					LeftHiCount = item.LeftHiCount,
					LeftLowCount = item.LeftLowCount,
					RightHiCount = item.RightHiCount,
					RightLowCount = item.RightLowCount,
					MainKind = item.mainKind.ToString(),
					StpCount = item.stpCount.ToString(),
					StpDm = item.stpDm.ToString(),
					StpPitch = item.stpPitch.ToString(),
					StpKind = item.stpKind.ToString(),
					Uchinori = item.Uchinori
				};
				list.Add(ecoRenOriginal);
			}
			return list;
		}

	}
}
