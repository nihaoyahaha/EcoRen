using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace EcoRen_ReportExporterMain
{
	public partial class SearchProductForm : BaseForm
	{
		public string strTarget="";

		public SearchProductForm()
		{
			InitializeComponent();
		}

		private void button_SearchExec_Click(object sender, EventArgs e)
		{
			strTarget = textBox_TargetString.Text;
		}
	}
}
