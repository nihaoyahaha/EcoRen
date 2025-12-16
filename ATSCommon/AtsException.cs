using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

using System.Windows.Forms;

namespace ATSCommon
{
	public class AtsException : ApplicationException
	{
		public AtsException() : base() { }
		public AtsException(string Message) : base(Message) { }
		public AtsException(string Message, Exception ex) : base(Message, ex) { }
	}

	public class ATSMessageBox
	{
		static public void ShowWarning(string Message)
		{
			MessageBox.Show(Message, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
		}
		static public void ShowErrer(string Message)
		{
			MessageBox.Show(Message, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Error);
		}
		static public void ShowInformation(string Message)
		{
			MessageBox.Show(Message, "お知らせ", MessageBoxButtons.OK, MessageBoxIcon.Information);
		}
	}
}
