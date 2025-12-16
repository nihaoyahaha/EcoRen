namespace ATSTextBox
{
	partial class MyPathBoxControl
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
			this.myLetterBox_Path = new MyLetterBox();
			this.button_RefFolder = new System.Windows.Forms.Button();
			this.SuspendLayout();
			// 
			// myLetterBox_Path
			// 
			this.myLetterBox_Path.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Left | System.Windows.Forms.AnchorStyles.Right)));
			this.myLetterBox_Path.DecimalEnter = false;
			this.myLetterBox_Path.EnterEvent = false;
			this.myLetterBox_Path.EnterIsTab = true;
			this.myLetterBox_Path.Float = false;
			this.myLetterBox_Path.Letter = true;
			this.myLetterBox_Path.Location = new System.Drawing.Point(0, 0);
			this.myLetterBox_Path.MinusBack = true;
			this.myLetterBox_Path.Name = "myLetterBox_Path";
			this.myLetterBox_Path.Number = true;
			this.myLetterBox_Path.Other = true;
			this.myLetterBox_Path.Size = new System.Drawing.Size(148, 23);
			this.myLetterBox_Path.TabIndex = 0;
			// 
			// button_RefFolder
			// 
			this.button_RefFolder.Anchor = System.Windows.Forms.AnchorStyles.Right;
			this.button_RefFolder.Location = new System.Drawing.Point(154, 0);
			this.button_RefFolder.Name = "button_RefFolder";
			this.button_RefFolder.Size = new System.Drawing.Size(46, 23);
			this.button_RefFolder.TabIndex = 1;
			this.button_RefFolder.Text = "...";
			this.button_RefFolder.UseVisualStyleBackColor = true;
			// 
			// MyPathBoxControl
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.Controls.Add(this.button_RefFolder);
			this.Controls.Add(this.myLetterBox_Path);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.MaximumSize = new System.Drawing.Size(800, 23);
			this.MinimumSize = new System.Drawing.Size(200, 23);
			this.Name = "MyPathBoxControl";
			this.Size = new System.Drawing.Size(200, 23);
			this.ResumeLayout(false);
			this.PerformLayout();

		}

		#endregion

		private MyLetterBox myLetterBox_Path;
		private System.Windows.Forms.Button button_RefFolder;
	}
}
