namespace ATSTextBox
{
	partial class TeityakuTextBox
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
            this.atsTextBox_Num = new ATSTextBox();
            this.SuspendLayout();
            // 
            // atsTextBox_Num
            // 
            this.atsTextBox_Num.BorderStyle = System.Windows.Forms.BorderStyle.None;
            this.atsTextBox_Num.Location = new System.Drawing.Point(3, 1);
            this.atsTextBox_Num.Margin = new System.Windows.Forms.Padding(0);
            this.atsTextBox_Num.MaxLength = 3;
            this.atsTextBox_Num.Name = "atsTextBox_Num";
            this.atsTextBox_Num.NumValue = 0;
            this.atsTextBox_Num.Size = new System.Drawing.Size(24, 16);
            this.atsTextBox_Num.TabIndex = 0;
            this.atsTextBox_Num.Text = "0";
            this.atsTextBox_Num.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.atsTextBox_Num.Enter += new System.EventHandler(this.atsTextBox_Num_Enter);
            // 
            // TeityakuTextBox
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.White;
            this.Controls.Add(this.atsTextBox_Num);
            this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
            this.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.Name = "TeityakuTextBox";
            this.Size = new System.Drawing.Size(37, 19);
            this.Paint += new System.Windows.Forms.PaintEventHandler(this.TeityakuTextBox_Paint);
            this.ResumeLayout(false);
            this.PerformLayout();

		}

		#endregion

		private ATSTextBox atsTextBox_Num;
	}
}
