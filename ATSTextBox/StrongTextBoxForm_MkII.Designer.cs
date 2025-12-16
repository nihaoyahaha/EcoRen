namespace ATSTextBox
{
	partial class StrongTextBoxForm_MkII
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
			this.listBox_Main = new MyListBox() ;
			this.SuspendLayout();
			// 
			// listBox_Main
			// 
			this.listBox_Main.BorderStyle = System.Windows.Forms.BorderStyle.None;
			this.listBox_Main.FormattingEnabled = true;
			this.listBox_Main.ItemHeight = 16;
			this.listBox_Main.Items.AddRange(new object[] {
            "D",
            "S",
            "H",
            "U"});
			this.listBox_Main.Location = new System.Drawing.Point(0, 0);
			this.listBox_Main.Margin = new System.Windows.Forms.Padding(0);
			this.listBox_Main.Name = "listBox_Main";
			this.listBox_Main.Size = new System.Drawing.Size(14, 64);
			this.listBox_Main.TabIndex = 0;
			// 
			// StrongTextBoxForm_MkII
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.ClientSize = new System.Drawing.Size(14, 64);
			this.Controls.Add(this.listBox_Main);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
			this.Name = "StrongTextBoxForm_MkII";
			this.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
			this.Text = "StrongTextBoxForm_MkII";
			this.ResumeLayout(false);

		}

		#endregion

		private MyListBox listBox_Main;
	}
}