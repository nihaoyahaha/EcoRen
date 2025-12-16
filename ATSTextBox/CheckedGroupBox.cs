using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Drawing;
using System.ComponentModel;


using ATSGraphics;

namespace ATSTextBox
{
	public class CheckedGroupBox : Panel
	{
		[Category("オリジナルインターフェース")]
		[Description("チェックボックスのタイトル")]
		public string Title
		{
			get
			{
				return _Title.Text;
			}
			set
			{
				_Title.Text = value;
			}
		}
		[Category("オリジナルインターフェース")]
		[Description("子コントロールのEnable")]
		public bool AutoEnable { get; set; }
		[Category("オリジナルインターフェース")]
		[Description("GroupBoxのEnable")]
		public bool Checked
		{
			get
			{
				return _Title.Checked;
			}
			set
			{
				_Title.Checked = value;
			}
		}

		private MyCheckBox _Title = new MyCheckBox();
		
		public CheckedGroupBox()
			: base()
		{
			_Title.Location = new Point(12, 0);
			_Title.AutoSize = true;
			_Title.CheckedChanged += _Title_CheckedChanged;
			this.Controls.Add(_Title);

			this.Paint += CheckedGroupBox_Paint;
			this.ControlAdded += CheckedGroupBox_ControlAdded;


		}

		public event EventHandler CheckedChanged = null;
		private void _Title_CheckedChanged(object sender, EventArgs e)
		{
			if (CheckedChanged != null) CheckedChanged(this, new EventArgs()); 
		}

		private void CheckedGroupBox_ControlAdded(object sender, ControlEventArgs e)
		{
			if (AutoEnable) _Title.Add(e.Control);
		}

		private void CheckedGroupBox_Paint(object sender, PaintEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);

			Color colH = SystemColors.ControlLightLight;
			Color colD = SystemColors.ControlLight;

			int y1 = (_Title.Top + _Title.Bottom) / 2;
			int y2 = this.Height - 1;
			int x1 = 0;
			int x2 = _Title.Left;
			int x3 = _Title.Right;
			int x4 = this.Width - 1;

			Gr.Line(x1, y1, x2, y1, 1, colD);
			Gr.Line(x1, y1 + 1, x2, y1 + 1, 1, colH);
			Gr.Line(x3, y1, x4, y1, 1, colD);
			Gr.Line(x3, y1 + 1, x4, y1 + 1, 1, colH);
			Gr.Line(x1, y2 - 1, x4, y2 - 1, 1, colD);
			Gr.Line(x1, y2, x4, y2, 1, colH);

			Gr.Line(x1, y1, x1, y2, 1, colD);
			Gr.Line(x1 + 1, y1, x1 + 1, y2, 1, colH);
			Gr.Line(x4 - 1, y1, x4 - 1, y2, 1, colD);
			Gr.Line(x4, y1, x4, y2, 1, colH);

		}

	}

	public class RadioGroupBox : Panel
	{
		[Category("オリジナルインターフェース")]
		[Description("チェックボックスのタイトル")]
		public string Title
		{
			get
			{
				return _Title.Text;
			}
			set
			{
				_Title.Text = value;
			}
		}
		[Category("オリジナルインターフェース")]
		[Description("子コントロールのEnable")]
		public bool AutoEnable { get; set; }
		[Category("オリジナルインターフェース")]
		[Description("GroupBoxのEnable")]
		public bool Checked
		{
			get
			{
				return _Title.Checked;
			}
			set
			{
				_Title.Checked = value;
			}
		}

		private MyRadioButton _Title = new MyRadioButton();

		private List<RadioGroupBox> _GroupControl = new List<RadioGroupBox>();

		/// <summary>
		/// コンストラクタ
		/// </summary>
		public RadioGroupBox()
			: base()
		{
			_Title.Location = new Point(12, 0);
			_Title.AutoSize = true;
			_Title.CheckedChanged += _Title_CheckedChanged;
			this.Controls.Add(_Title);

			this.Paint += RadioGroupBox_Paint;
			this.ControlAdded += RadioGroupBox_ControlAdded;

		}

		public event EventHandler CheckedChanged = null;
		private void _Title_CheckedChanged(object sender, EventArgs e)
		{
			if (CheckedChanged != null) CheckedChanged(this, new EventArgs());
			if (this.Checked)
			{
				foreach (RadioGroupBox ctrl in _GroupControl)
				{
					ctrl.Checked = false;
				}

			}
		}

		private void RadioGroupBox_ControlAdded(object sender, ControlEventArgs e)
		{
			if (AutoEnable) _Title.Add(e.Control);
		}

		
		/// <summary>
		/// グループ化するRadioGroupBoxを加える
		/// </summary>
		/// <param name="ctrl"></param>
		public void AddGroupControl(RadioGroupBox ctrl)
		{
			_GroupControl.Add(ctrl);
			ctrl.CheckedChanged += ctrl_CheckedChanged;
		}

		private void ctrl_CheckedChanged(object sender, EventArgs e)
		{
			RadioGroupBox target = (RadioGroupBox)sender;
			if (target.Checked)
			{
				this.Checked = false;
				foreach (RadioGroupBox ctrl in _GroupControl)
				{
					if (ctrl != target) ctrl.Checked = false;
				}
			}
		}

		private void RadioGroupBox_Paint(object sender, PaintEventArgs e)
		{
			ATSDraw Gr = new ATSDraw(e.Graphics);

			Color colH = SystemColors.ControlLightLight;
			Color colD = SystemColors.ControlLight;

			int y1 = (_Title.Top + _Title.Bottom) / 2;
			int y2 = this.Height - 1;
			int x1 = 0;
			int x2 = _Title.Left;
			int x3 = _Title.Right;
			int x4 = this.Width - 1;

			Gr.Line(x1, y1, x2, y1, 1, colD);
			Gr.Line(x1, y1 + 1, x2, y1 + 1, 1, colH);
			Gr.Line(x3, y1, x4, y1, 1, colD);
			Gr.Line(x3, y1 + 1, x4, y1 + 1, 1, colH);
			Gr.Line(x1, y2 - 1, x4, y2 - 1, 1, colD);
			Gr.Line(x1, y2, x4, y2, 1, colH);

			Gr.Line(x1, y1, x1, y2, 1, colD);
			Gr.Line(x1 + 1, y1, x1 + 1, y2, 1, colH);
			Gr.Line(x4 - 1, y1, x4 - 1, y2, 1, colD);
			Gr.Line(x4, y1, x4, y2, 1, colH);

		}

	}
	
	public class MyCheckBox : CheckBox
	{
		private List<Control> _Collections = new List<Control>();
		public List<Control> Collections
		{
			get
			{
				return _Collections;
			}
		}
		[Category("表示")]
		public Color SelectedColor { get; set; }
		[Category("表示")]
		public Color UnSelectedColor { get; set; }

		public MyCheckBox()
			: base()
		{
			SelectedColor = SystemColors.ControlText;
			UnSelectedColor = SystemColors.ControlText;

			this.CheckedChanged += MyCheckBox_CheckedChanged;
			MyCheckBox_CheckedChanged(null, null);
		}

		private void MyCheckBox_CheckedChanged(object sender, EventArgs e)
		{
			foreach (Control ctrl in _Collections) ctrl.Enabled = this.Checked;
			if (Checked) ForeColor = SelectedColor;
			else ForeColor = UnSelectedColor;
		}

		public void Add(Control item)
		{
			_Collections.Add(item);
			item.Enabled = this.Checked;
		}
	}

	public class MyRadioButton : RadioButton
	{
		private List<Control> _Collections = new List<Control>();
		public List<Control> Collections
		{
			get
			{
				return _Collections;
			}
		}
		[Category("表示")]
		public Color SelectedColor { get; set; }
		[Category("表示")]
		public Color UnSelectedColor { get; set; }

		public MyRadioButton()
			: base()
		{
			SelectedColor = SystemColors.ControlText;
			UnSelectedColor = SystemColors.ControlText;

			MyRadioButton_CheckedChanged(null, null);
			this.CheckedChanged += MyRadioButton_CheckedChanged;

		}

		private void MyRadioButton_CheckedChanged(object sender, EventArgs e)
		{
			foreach (Control ctrl in _Collections) ctrl.Enabled = this.Checked;
			if (Checked) ForeColor = SelectedColor;
			else ForeColor = UnSelectedColor;
		}

		public void Add(Control item)
		{
			_Collections.Add(item);
			item.Enabled = this.Checked;
		}

	}
}
