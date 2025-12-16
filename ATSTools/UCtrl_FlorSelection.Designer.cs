namespace ATSTools
{
	partial class UCtrl_FlorSelection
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
			this.listBox_Main = new System.Windows.Forms.ListBox();
			this.SuspendLayout();
			// 
			// listBox_Main
			// 
			this.listBox_Main.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
			this.listBox_Main.DrawMode = System.Windows.Forms.DrawMode.OwnerDrawFixed;
			this.listBox_Main.FormattingEnabled = true;
			this.listBox_Main.ItemHeight = 16;
			this.listBox_Main.Location = new System.Drawing.Point(0, 0);
			this.listBox_Main.Margin = new System.Windows.Forms.Padding(0);
			this.listBox_Main.Name = "listBox_Main";
			this.listBox_Main.Size = new System.Drawing.Size(141, 276);
			this.listBox_Main.TabIndex = 0;
			// 
			// UCtrl_FlorSelection
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.AutoScroll = true;
			this.Controls.Add(this.listBox_Main);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.Name = "UCtrl_FlorSelection";
			this.Size = new System.Drawing.Size(141, 276);
			this.ResumeLayout(false);

		}

		#endregion

		private System.Windows.Forms.ListBox listBox_Main;
	}
}
