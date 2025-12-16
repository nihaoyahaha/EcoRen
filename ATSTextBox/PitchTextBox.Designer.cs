namespace ATSTextBox
{
	partial class PitchTextBox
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
            this.atsTextBox_pitch = new ATSTextBox();
            this.SuspendLayout();
            // 
            // atsTextBox_pitch
            // 
            this.atsTextBox_pitch.BorderStyle = System.Windows.Forms.BorderStyle.None;
            this.atsTextBox_pitch.Location = new System.Drawing.Point(11, 1);
            this.atsTextBox_pitch.Margin = new System.Windows.Forms.Padding(0);
            this.atsTextBox_pitch.MaxLength = 4;
            this.atsTextBox_pitch.Name = "atsTextBox_pitch";
            this.atsTextBox_pitch.NumValue = 0;
            this.atsTextBox_pitch.Size = new System.Drawing.Size(32, 16);
            this.atsTextBox_pitch.TabIndex = 0;
            this.atsTextBox_pitch.Text = "0";
            this.atsTextBox_pitch.TextChanged += new System.EventHandler(this.atsTextBox_pitch_TextChanged);
            this.atsTextBox_pitch.Enter += new System.EventHandler(this.atsTextBox_pitch_Enter);
            // 
            // PitchTextBox
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.White;
            this.Controls.Add(this.atsTextBox_pitch);
            this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
            this.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.Name = "PitchTextBox";
            this.Size = new System.Drawing.Size(44, 19);
            this.Paint += new System.Windows.Forms.PaintEventHandler(this.PitchTextBox_Paint);
            this.ResumeLayout(false);
            this.PerformLayout();

		}

		#endregion

		private ATSTextBox atsTextBox_pitch;
	}
}
