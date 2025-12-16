namespace ATSTextBox
{
	partial class RingPitchControl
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
			this.atsTextBox_Pitch = new ATSTextBox();
			this.SuspendLayout();
			// 
			// atsTextBox_Pitch
			// 
			this.atsTextBox_Pitch.BorderStyle = System.Windows.Forms.BorderStyle.None;
			this.atsTextBox_Pitch.Location = new System.Drawing.Point(18, 1);
			this.atsTextBox_Pitch.MaxLength = 4;
			this.atsTextBox_Pitch.Name = "atsTextBox_Pitch";
			this.atsTextBox_Pitch.NumValue = 0;
			this.atsTextBox_Pitch.Size = new System.Drawing.Size(32, 16);
			this.atsTextBox_Pitch.TabIndex = 0;
			this.atsTextBox_Pitch.Text = "0";
			this.atsTextBox_Pitch.Leave += new System.EventHandler(this.atsTextBox_Pitch_Leave);
			// 
			// RingPitchControl
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.Controls.Add(this.atsTextBox_Pitch);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.Name = "RingPitchControl";
			this.Size = new System.Drawing.Size(52, 18);
			this.Paint += new System.Windows.Forms.PaintEventHandler(this.RingPitchControl_Paint);
			this.ResumeLayout(false);
			this.PerformLayout();

		}

		#endregion

		private ATSTextBox atsTextBox_Pitch;

	}
}
