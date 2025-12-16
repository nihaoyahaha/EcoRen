namespace ATSTools
{
	partial class SaveWarningForm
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
			this.label_Message = new System.Windows.Forms.Label();
			this.radioButton_Return = new System.Windows.Forms.RadioButton();
			this.radioButton_Save = new System.Windows.Forms.RadioButton();
			this.radioButton_Quit = new System.Windows.Forms.RadioButton();
			this.button_OK = new System.Windows.Forms.Button();
			this.SuspendLayout();
			// 
			// label_Message
			// 
			this.label_Message.Font = new System.Drawing.Font("ＭＳ ゴシック", 14F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.label_Message.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(100)))), ((int)(((byte)(150)))), ((int)(((byte)(200)))));
			this.label_Message.Location = new System.Drawing.Point(12, 25);
			this.label_Message.Name = "label_Message";
			this.label_Message.Size = new System.Drawing.Size(396, 36);
			this.label_Message.TabIndex = 0;
			this.label_Message.Text = "保存しないで終了しますか？";
			this.label_Message.TextAlign = System.Drawing.ContentAlignment.TopCenter;
			// 
			// radioButton_Return
			// 
			this.radioButton_Return.Checked = true;
			this.radioButton_Return.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
			this.radioButton_Return.Location = new System.Drawing.Point(111, 79);
			this.radioButton_Return.Name = "radioButton_Return";
			this.radioButton_Return.Size = new System.Drawing.Size(197, 30);
			this.radioButton_Return.TabIndex = 1;
			this.radioButton_Return.TabStop = true;
			this.radioButton_Return.Text = "　　戻る";
			this.radioButton_Return.UseVisualStyleBackColor = true;
			// 
			// radioButton_Save
			// 
			this.radioButton_Save.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
			this.radioButton_Save.Location = new System.Drawing.Point(111, 115);
			this.radioButton_Save.Name = "radioButton_Save";
			this.radioButton_Save.Size = new System.Drawing.Size(197, 30);
			this.radioButton_Save.TabIndex = 2;
			this.radioButton_Save.Text = "　　保存終了";
			this.radioButton_Save.UseVisualStyleBackColor = true;
			// 
			// radioButton_Quit
			// 
			this.radioButton_Quit.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
			this.radioButton_Quit.Location = new System.Drawing.Point(111, 151);
			this.radioButton_Quit.Name = "radioButton_Quit";
			this.radioButton_Quit.Size = new System.Drawing.Size(197, 30);
			this.radioButton_Quit.TabIndex = 3;
			this.radioButton_Quit.Text = "　　保存しないで終了";
			this.radioButton_Quit.UseVisualStyleBackColor = true;
			// 
			// button_OK
			// 
			this.button_OK.Location = new System.Drawing.Point(160, 210);
			this.button_OK.Name = "button_OK";
			this.button_OK.Size = new System.Drawing.Size(100, 30);
			this.button_OK.TabIndex = 7;
			this.button_OK.Text = "OK";
			this.button_OK.UseVisualStyleBackColor = true;
			this.button_OK.Click += new System.EventHandler(this.button_OK_Click);
			// 
			// SaveWarningForm
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.ClientSize = new System.Drawing.Size(420, 252);
			this.ControlBox = false;
			this.Controls.Add(this.button_OK);
			this.Controls.Add(this.radioButton_Quit);
			this.Controls.Add(this.radioButton_Save);
			this.Controls.Add(this.radioButton_Return);
			this.Controls.Add(this.label_Message);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
			this.Name = "SaveWarningForm";
			this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
			this.Text = "終了しようとしています。";
			this.ResumeLayout(false);

		}

		#endregion

		private System.Windows.Forms.Label label_Message;
		private System.Windows.Forms.RadioButton radioButton_Return;
		private System.Windows.Forms.RadioButton radioButton_Save;
		private System.Windows.Forms.RadioButton radioButton_Quit;
		private System.Windows.Forms.Button button_OK;
	}
}