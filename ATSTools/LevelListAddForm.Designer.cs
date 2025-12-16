namespace ATSTools
{
	partial class LevelListAddForm
	{
		/// <summary>
		/// Required designer variable.
		/// </summary>
		private System.ComponentModel.IContainer components = null;

		/// <summary>
		/// Clean up any resources being used.
		/// </summary>
		/// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
		protected override void Dispose(bool disposing)
		{
			if (disposing && (components != null))
			{
				components.Dispose();
			}
			base.Dispose(disposing);
		}

		#region Windows Form Designer generated code

		/// <summary>
		/// Required method for Designer support - do not modify
		/// the contents of this method with the code editor.
		/// </summary>
		private void InitializeComponent()
		{
			this.colorDialog = new System.Windows.Forms.ColorDialog();
			this.button_SetColor = new System.Windows.Forms.Button();
			this.comboBox_Pattern = new System.Windows.Forms.ComboBox();
			this.panel_Color = new System.Windows.Forms.Panel();
			this.button_OK = new System.Windows.Forms.Button();
			this.button_Cancel = new System.Windows.Forms.Button();
			this.textBox_Level = new System.Windows.Forms.TextBox();
			this.panel_Color.SuspendLayout();
			this.SuspendLayout();
			// 
			// button_SetColor
			// 
			this.button_SetColor.Location = new System.Drawing.Point(46, 0);
			this.button_SetColor.Name = "button_SetColor";
			this.button_SetColor.Size = new System.Drawing.Size(43, 24);
			this.button_SetColor.TabIndex = 0;
			this.button_SetColor.Text = "色";
			this.button_SetColor.UseVisualStyleBackColor = true;
			this.button_SetColor.Click += new System.EventHandler(this.button_SetColor_Click);
			// 
			// comboBox_Pattern
			// 
			this.comboBox_Pattern.BackColor = System.Drawing.Color.Black;
			this.comboBox_Pattern.DrawMode = System.Windows.Forms.DrawMode.OwnerDrawFixed;
			this.comboBox_Pattern.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
			this.comboBox_Pattern.Font = new System.Drawing.Font("ＭＳ ゴシック", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(128)));
			this.comboBox_Pattern.FormattingEnabled = true;
			this.comboBox_Pattern.Location = new System.Drawing.Point(205, 11);
			this.comboBox_Pattern.Name = "comboBox_Pattern";
			this.comboBox_Pattern.Size = new System.Drawing.Size(143, 24);
			this.comboBox_Pattern.TabIndex = 2;
			this.comboBox_Pattern.DrawItem += new System.Windows.Forms.DrawItemEventHandler(this.comboBox_Pattern_DrawItem);
			// 
			// panel_Color
			// 
			this.panel_Color.Controls.Add(this.button_SetColor);
			this.panel_Color.Location = new System.Drawing.Point(107, 12);
			this.panel_Color.Name = "panel_Color";
			this.panel_Color.Size = new System.Drawing.Size(92, 24);
			this.panel_Color.TabIndex = 1;
			this.panel_Color.Paint += new System.Windows.Forms.PaintEventHandler(this.panel_Color_Paint);
			// 
			// button_OK
			// 
			this.button_OK.DialogResult = System.Windows.Forms.DialogResult.OK;
			this.button_OK.Location = new System.Drawing.Point(97, 52);
			this.button_OK.Name = "button_OK";
			this.button_OK.Size = new System.Drawing.Size(75, 29);
			this.button_OK.TabIndex = 3;
			this.button_OK.Text = "OK";
			this.button_OK.UseVisualStyleBackColor = true;
			this.button_OK.Click += new System.EventHandler(this.button_OK_Click);
			// 
			// button_Cancel
			// 
			this.button_Cancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;
			this.button_Cancel.Location = new System.Drawing.Point(188, 52);
			this.button_Cancel.Name = "button_Cancel";
			this.button_Cancel.Size = new System.Drawing.Size(75, 29);
			this.button_Cancel.TabIndex = 4;
			this.button_Cancel.Text = "キャンセル";
			this.button_Cancel.UseVisualStyleBackColor = true;
			// 
			// textBox_Level
			// 
			this.textBox_Level.Font = new System.Drawing.Font("ＭＳ ゴシック", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(128)));
			this.textBox_Level.Location = new System.Drawing.Point(12, 13);
			this.textBox_Level.Name = "textBox_Level";
			this.textBox_Level.Size = new System.Drawing.Size(78, 23);
			this.textBox_Level.TabIndex = 0;
			// 
			// LevelListAddForm
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.ClientSize = new System.Drawing.Size(360, 99);
			this.Controls.Add(this.textBox_Level);
			this.Controls.Add(this.button_Cancel);
			this.Controls.Add(this.button_OK);
			this.Controls.Add(this.panel_Color);
			this.Controls.Add(this.comboBox_Pattern);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
			this.MaximizeBox = false;
			this.MinimizeBox = false;
			this.Name = "LevelListAddForm";
			this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
			this.Text = "LevelListAddForm";
			this.Load += new System.EventHandler(this.LevelListAddForm_Load);
			this.panel_Color.ResumeLayout(false);
			this.ResumeLayout(false);
			this.PerformLayout();

		}

		#endregion

		private System.Windows.Forms.ColorDialog colorDialog;
		private System.Windows.Forms.Button button_SetColor;
		private System.Windows.Forms.ComboBox comboBox_Pattern;
		private System.Windows.Forms.Panel panel_Color;
		private System.Windows.Forms.Button button_OK;
		private System.Windows.Forms.Button button_Cancel;
		private System.Windows.Forms.TextBox textBox_Level;
	}
}