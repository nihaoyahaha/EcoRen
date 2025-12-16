using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

using System.Xml;
using System.IO;
using System.Diagnostics;

namespace GirData.Xml
{
	public class MyXml
	{
		private XmlDocument _XDoc;

		public MyXml()
		{
			_XDoc = new XmlDocument();
		}

		#region 書き出し

		/// <summary>
		/// XML書き出しのスタート
		/// </summary>
		/// <param name="rootTagName"></param>
		/// <returns></returns>
		public XmlElement StartXML(string rootTagName)
		{
			XmlDeclaration XDec = _XDoc.CreateXmlDeclaration("1.0", "UTF-8", null);
			XmlElement RootElement = _XDoc.CreateElement(rootTagName);
			_XDoc.AppendChild(XDec);
			_XDoc.AppendChild(RootElement);
			
			return RootElement;
		}

		public XmlElement AddElement(XmlElement Parent, string TagName)
		{
			XmlElement element = _XDoc.CreateElement(TagName);
			Parent.AppendChild(element);

			return element;
		}


		public XmlElement AddElement<T>(XmlElement Parent, string TagName,T value)
		{
			XmlElement element=_XDoc.CreateElement(TagName);
			Parent.AppendChild(element);
			element.InnerText = value.ToString();

			return element;
		}

		public void AddAttlibute(XmlElement Element, string Attlibute, string value)
		{
			XmlAttribute att = _XDoc.CreateAttribute(Attlibute);
			att.InnerText = value;
			Element.Attributes.Append(att);
		}

		public void AddComment(XmlElement Parent, string strComment)
		{
			var com = _XDoc.CreateComment(strComment);
			Parent.AppendChild(com);

		}

		public bool Save(string Filename)
		{
			try
			{
				var dir = Path.GetDirectoryName(Filename);
				Directory.CreateDirectory(dir);

				_XDoc.Save(Filename);
			}
			catch
			{
				return false;
			}
			return true;
		}

		#endregion


		#region 読み込み
		
		public XmlElement Load(string Filename)
		{
			try
			{
				_XDoc.Load(Filename);
				return _XDoc.DocumentElement;
			}
			catch
			{
				return null;
			}
		}

		public XmlElement ReadElement(XmlElement Parent, string TagName)
		{
			try
			{
				if (Parent == null) return null;
				var Nodes = Parent.GetElementsByTagName(TagName);
				if (Nodes.Count != 0)
				{
					XmlElement element = (XmlElement)Nodes.Item(0);
					return element;
				}
				else
				{
					return null;
				}
			}
			catch
			{
				return null;
			}
		}


		public void ReadElement(XmlElement Parent, string TagName, ref int Value)
		{
			try
			{
				if (Parent == null) return;

				var Nodes = Parent.GetElementsByTagName(TagName);

				if (Nodes.Count != 0)
				{
					XmlElement element = (XmlElement)Nodes.Item(0);
					string str = element.InnerText;

					int.TryParse(str, out Value);
				}
				else
				{
					//Value = 0;
				}
			}
			catch
			{
				//Value = 0;
			}
		}

		public void ReadElement(XmlElement Parent, string TagName, ref bool Value)
		{
			try
			{
				if (Parent == null) return;

				var Nodes = Parent.GetElementsByTagName(TagName);

				if (Nodes.Count != 0)
				{
					XmlElement element = (XmlElement)Nodes.Item(0);
					string str = element.InnerText;
					switch (str)
					{
						case "True": Value = true; break;
						default:
						case "False": Value = false; break;
					}

				}
				else
				{
					//Value = false;
				}
			}
			catch
			{
				//Value = false;
			}
		}

		public void ReadElement(XmlElement Parent, string TagName, ref long Value)
		{
			try
			{
				if (Parent == null) return;

				var Nodes = Parent.GetElementsByTagName(TagName);
				if (Nodes.Count != 0)
				{

					XmlElement element = (XmlElement)Nodes.Item(0);
					string str = element.InnerText;

					long.TryParse(str, out Value);
				}
				else
				{
					//Value = 0;
				}
			}
			catch
			{
				//Value = 0;
			}
		}

		public void ReadElement(XmlElement Parent, string TagName, ref double Value)
		{
			try
			{
				if (Parent == null) return;

				var Nodes = Parent.GetElementsByTagName(TagName);

				if (Nodes.Count != 0)
				{
					XmlElement element = (XmlElement)Nodes.Item(0);
					string str = element.InnerText;

					double.TryParse(str, out Value);
				}
				else
				{
					//Value = 0;
				}
			}
			catch
			{
				//Value = 0;
			}
		}

		public void ReadElement(XmlElement Parent, string TagName, ref string Value)
		{
			try
			{
				if (Parent == null) return;

				var Nodes = Parent.GetElementsByTagName(TagName);

				if (Nodes.Count != 0)
				{
					XmlElement element = (XmlElement)Nodes.Item(0);
					if (element == null)
					{
						//Value = "";
					}
					else
					{
						Value = element.InnerText;
					}
				}
				else
				{
					//Value = "";
				}
			}
			catch
			{
				//Value = "";
			}
		}

		public List<XmlElement> ReadElements(XmlElement Parent, string TagName)
		{
			List<XmlElement> Elements = new List<XmlElement>();
			try
			{
				if (Parent == null) { return Elements; }

				XmlNodeList Nodes = Parent.GetElementsByTagName(TagName);
				foreach (XmlNode node in Nodes)
				{
					Elements.Add((XmlElement)node);
				}
			}
			catch
			{
			}
			return Elements;
		}

		public void ReadElement<T>(XmlElement Parent, string TagName, ref T Value)
		{
			try
			{
				if (Parent == null) return;

				var Nodes = Parent.GetElementsByTagName(TagName);

				if (Nodes.Count != 0)
				{
					XmlElement element = (XmlElement)Nodes.Item(0);
					string str = element.InnerText;
					int num;
					int.TryParse(str, out num);
					Value = (T)Enum.ToObject(typeof(T), num);
				}
				else
				{
					//Value = 0;
				}
			}
			catch
			{
				//Value = 0;
			}
		}


		#endregion
	}
}
