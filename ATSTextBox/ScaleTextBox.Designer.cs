namespace ATSTextBox
{
	partial class ScaleTextBox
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
			this.atsTextBox_scale = new ATSTextBox();
			this.SuspendLayout();
			// 
			// atsTextBox_scale
			// 
			this.atsTextBox_scale.BorderStyle = System.Windows.Forms.BorderStyle.None;
			this.atsTextBox_scale.Location = new System.Drawing.Point(3, 1);
			this.atsTextBox_scale.MaxLength = 4;
			this.atsTextBox_scale.Name = "atsTextBox_scale";
			this.atsTextBox_scale.NumValue = 0;
			this.atsTextBox_scale.Size = new System.Drawing.Size(32, 16);
			this.atsTextBox_scale.TabIndex = 0;
			this.atsTextBox_scale.Text = "0";
			this.atsTextBox_scale.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
			this.atsTextBox_scale.Enter += new System.EventHandler(this.atsTextBox_scale_Enter);
			// 
			// ScaleTextBox
			// 
			this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
			this.BackColor = System.Drawing.Color.White;
			this.Controls.Add(this.atsTextBox_scale);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(128)));
			this.Margin = new System.Windows.Forms.Padding(4);
			this.Name = "ScaleTextBox";
			this.Size = new System.Drawing.Size(54, 18);
			this.Paint += new System.Windows.Forms.PaintEventHandler(this.ScaleTextBox_Paint);
			this.ResumeLayout(false);
			this.PerformLayout();

		}

		#endregion

		private ATSTextBox atsTextBox_scale;
	}
}
