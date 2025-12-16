namespace ATSTextBox
{
	partial class StrongDmControl_MkII
	{
		/// <summary> 
		/// 必要なデザイナー変数です。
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

		#region コンポーネント デザイナーで生成されたコード

		/// <summary> 
		/// デザイナー サポートに必要なメソッドです。このメソッドの内容を 
		/// コード エディターで変更しないでください。
		/// </summary>
		private void InitializeComponent()
		{
			this.textBox_Strong = new StrongTextBox();
			this.myLetterBox_Dm = new MyLetterBox();
			this.SuspendLayout();
			// 
			// textBox_Strong
			// 
			this.textBox_Strong.ImeMode = System.Windows.Forms.ImeMode.Off;
			this.textBox_Strong.Location = new System.Drawing.Point(0, 0);
			this.textBox_Strong.Margin = new System.Windows.Forms.Padding(0);
			this.textBox_Strong.MaxLength = 1;
			this.textBox_Strong.Name = "textBox_Strong";
			this.textBox_Strong.Size = new System.Drawing.Size(14, 23);
			this.textBox_Strong.TabIndex = 0;
			this.textBox_Strong.Text = "D";
			// 
			// myLetterBox_Dm
			// 
			this.myLetterBox_Dm.Absolute = false;
			this.myLetterBox_Dm.DecimalEnter = false;
			this.myLetterBox_Dm.EnterEvent = false;
			this.myLetterBox_Dm.EnterIsTab = true;
			this.myLetterBox_Dm.Float = false;
			this.myLetterBox_Dm.Letter = false;
			this.myLetterBox_Dm.Location = new System.Drawing.Point(14, 0);
			this.myLetterBox_Dm.Margin = new System.Windows.Forms.Padding(0);
			this.myLetterBox_Dm.MaxLength = 2;
			this.myLetterBox_Dm.MinusBack = true;
			this.myLetterBox_Dm.Name = "myLetterBox_Dm";
			this.myLetterBox_Dm.Number = true;
			this.myLetterBox_Dm.Other = false;
			this.myLetterBox_Dm.Size = new System.Drawing.Size(22, 23);
			this.myLetterBox_Dm.TabIndex = 1;
			this.myLetterBox_Dm.Text = "13";
			// 
			// StrongDmControl_MkII
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.Controls.Add(this.myLetterBox_Dm);
			this.Controls.Add(this.textBox_Strong);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.Name = "StrongDmControl_MkII";
			this.Size = new System.Drawing.Size(36, 23);
			this.ResumeLayout(false);
			this.PerformLayout();

		}

		#endregion

		private StrongTextBox textBox_Strong;
		private MyLetterBox myLetterBox_Dm;
	}
}
