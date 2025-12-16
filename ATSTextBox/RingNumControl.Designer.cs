namespace ATSTextBox
{
	partial class RingNumControl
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
			this.label1 = new System.Windows.Forms.Label();
			this.atsTextBox_Num = new ATSTextBox();
			this.SuspendLayout();
			// 
			// label1
			// 
			this.label1.AutoSize = true;
			this.label1.Location = new System.Drawing.Point(28, 1);
			this.label1.Margin = new System.Windows.Forms.Padding(0);
			this.label1.Name = "label1";
			this.label1.Size = new System.Drawing.Size(16, 16);
			this.label1.TabIndex = 1;
			this.label1.Text = "-";
			// 
			// atsTextBox_Num
			// 
			this.atsTextBox_Num.BorderStyle = System.Windows.Forms.BorderStyle.None;
			this.atsTextBox_Num.Location = new System.Drawing.Point(2, 1);
			this.atsTextBox_Num.Margin = new System.Windows.Forms.Padding(3, 3, 2, 3);
			this.atsTextBox_Num.MaxLength = 3;
			this.atsTextBox_Num.Name = "atsTextBox_Num";
			this.atsTextBox_Num.NumValue = 0;
			this.atsTextBox_Num.Size = new System.Drawing.Size(24, 16);
			this.atsTextBox_Num.TabIndex = 0;
			this.atsTextBox_Num.Text = "0";
			this.atsTextBox_Num.Leave += new System.EventHandler(this.atsTextBox_Num_Leave);
			this.atsTextBox_Num.Enter += new System.EventHandler(this.atsTextBox_Num_Enter);
			// 
			// RingNumControl
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.Controls.Add(this.label1);
			this.Controls.Add(this.atsTextBox_Num);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.Name = "RingNumControl";
			this.Size = new System.Drawing.Size(42, 18);
			this.Load += new System.EventHandler(this.RingNumControl_Load);
			this.ResumeLayout(false);
			this.PerformLayout();

		}

		#endregion

		private System.Windows.Forms.Label label1;
		public ATSTextBox atsTextBox_Num;
	}
}
