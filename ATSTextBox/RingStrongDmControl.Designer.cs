namespace ATSTextBox
{
	partial class RingStrongDmControl
	{
		/// <summary> 
		/// 必要なデザイナ変数です。
		/// </summary>
		private System.ComponentModel.IContainer components = null;

		/// <summary> 
		/// 使用中のリソースをすべてクリーンアップします。
		/// </summary>
		/// <param name="disposing">マネージ リソースが破棄される場合 true、破棄されない場合は false です。</param>
		protected override void Dispose(bool disposing)
		{
			if (disposing && (components != null))
			{
				components.Dispose();
			}
			base.Dispose(disposing);
		}

		#region コンポーネント デザイナで生成されたコード

		/// <summary> 
		/// デザイナ サポートに必要なメソッドです。このメソッドの内容を 
		/// コード エディタで変更しないでください。
		/// </summary>
		private void InitializeComponent()
		{
			this.components = new System.ComponentModel.Container();
			this.strongTextBox_Strong = new　StrongTextBox();
			this.myTextBox_Dm = new MyTextBox();
			this.toolTip_Main = new System.Windows.Forms.ToolTip(this.components);
			this.SuspendLayout();
			// 
			// strongTextBox_Strong
			// 
			this.strongTextBox_Strong.BorderStyle = System.Windows.Forms.BorderStyle.None;
			this.strongTextBox_Strong.Location = new System.Drawing.Point(2, 1);
			this.strongTextBox_Strong.MaxLength = 1;
			this.strongTextBox_Strong.Name = "strongTextBox_Strong";
			this.strongTextBox_Strong.Size = new System.Drawing.Size(8, 16);
			this.strongTextBox_Strong.TabIndex = 0;
			this.toolTip_Main.SetToolTip(this.strongTextBox_Strong, "[+]キーか強度をクリックすると\r\n強度を変更できます。");
			this.strongTextBox_Strong.Leave += new System.EventHandler(this.strongTextBox_Strong_Leave);
			// 
			// myTextBox_Dm
			// 
			this.myTextBox_Dm.AutoCompleteCustomSource.AddRange(new string[] {
            "7.1",
            "9.0",
            "9.1",
            "10.0",
            "10.7",
            "12.6",
            "13.0",
            "16.0"});
			this.myTextBox_Dm.AutoCompleteMode = System.Windows.Forms.AutoCompleteMode.SuggestAppend;
			this.myTextBox_Dm.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.CustomSource;
			this.myTextBox_Dm.BorderStyle = System.Windows.Forms.BorderStyle.None;
			this.myTextBox_Dm.Location = new System.Drawing.Point(10, 1);
			this.myTextBox_Dm.MaxLength = 4;
			this.myTextBox_Dm.Name = "myTextBox_Dm";
			this.myTextBox_Dm.Size = new System.Drawing.Size(32, 16);
			this.myTextBox_Dm.TabIndex = 1;
			this.toolTip_Main.SetToolTip(this.myTextBox_Dm, "[+]キーか強度をクリックすると\r\n強度を変更できます。");
			this.myTextBox_Dm.TextChanged += new System.EventHandler(this.myTextBox_Dm_TextChanged);
			this.myTextBox_Dm.Leave += new System.EventHandler(this.myTextBox_Dm_Leave);
			this.myTextBox_Dm.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.myTextBox_Dm_KeyPress);
			// 
			// RingStrongDmControl
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.Controls.Add(this.myTextBox_Dm);
			this.Controls.Add(this.strongTextBox_Strong);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.Name = "RingStrongDmControl";
			this.Size = new System.Drawing.Size(44, 18);
			this.Paint += new System.Windows.Forms.PaintEventHandler(this.RingStrongDmControl_Paint);
			this.ResumeLayout(false);
			this.PerformLayout();

		}

		#endregion

		private StrongTextBox strongTextBox_Strong;
		private MyTextBox myTextBox_Dm;
		private System.Windows.Forms.ToolTip toolTip_Main;
	}
}
