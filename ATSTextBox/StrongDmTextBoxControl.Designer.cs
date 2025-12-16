namespace ATSTextBox
{
	partial class StrongDmTextBoxControl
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
            this.strongTextBox_Strong = new StrongTextBox();
            this.atsTextBox_Dm = new ATSTextBox();
            this.SuspendLayout();
            // 
            // strongTextBox_Strong
            // 
            this.strongTextBox_Strong.BorderStyle = System.Windows.Forms.BorderStyle.None;
            this.strongTextBox_Strong.Location = new System.Drawing.Point(3, 1);
            this.strongTextBox_Strong.Margin = new System.Windows.Forms.Padding(0);
            this.strongTextBox_Strong.MaxLength = 1;
            this.strongTextBox_Strong.Name = "strongTextBox_Strong";
            this.strongTextBox_Strong.Size = new System.Drawing.Size(8, 16);
            this.strongTextBox_Strong.TabIndex = 0;
            this.strongTextBox_Strong.TextChanged += new System.EventHandler(this.strongTextBox_Strong_TextChanged);
            // 
            // atsTextBox_Dm
            // 
            this.atsTextBox_Dm.BorderStyle = System.Windows.Forms.BorderStyle.None;
            this.atsTextBox_Dm.Location = new System.Drawing.Point(11, 1);
            this.atsTextBox_Dm.Margin = new System.Windows.Forms.Padding(0);
            this.atsTextBox_Dm.MaxLength = 2;
            this.atsTextBox_Dm.Name = "atsTextBox_Dm";
            this.atsTextBox_Dm.NumValue = 0;
            this.atsTextBox_Dm.Size = new System.Drawing.Size(16, 16);
            this.atsTextBox_Dm.TabIndex = 1;
            this.atsTextBox_Dm.Text = "0";
            this.atsTextBox_Dm.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.atsTextBox_Dm.TextChanged += new System.EventHandler(this.atsTextBox_Dm_TextChanged);
            // 
            // StrongDmTextBoxControl
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.White;
            this.Controls.Add(this.atsTextBox_Dm);
            this.Controls.Add(this.strongTextBox_Strong);
            this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
            this.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.Name = "StrongDmTextBoxControl";
            this.Size = new System.Drawing.Size(28, 19);
            this.ResumeLayout(false);
            this.PerformLayout();

		}

		#endregion

		private StrongTextBox strongTextBox_Strong;
		private ATSTextBox atsTextBox_Dm;
	}
}
