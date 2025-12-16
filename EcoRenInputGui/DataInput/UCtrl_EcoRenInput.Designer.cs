namespace EcoRenInputGui.DataInput
{
	partial class UCtrl_EcoRenInput
	{
		/// <summary> 
		/// 必要なデザイナー変数です。
		/// </summary>
		private System.ComponentModel.IContainer components = null;

		/// <summary> 
		/// 使用中のリソースをすべてクリーンアップします。
		/// </summary>
		/// <param name="disposing">マネージド リソースを破棄する場合は true を指定し、その他の場合は false を指定します。</param>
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
			this.vScrollBar = new System.Windows.Forms.VScrollBar();
			this.mousePanelControl_Main = new EciRecPanel();
			this.SuspendLayout();
			// 
			// vScrollBar
			// 
			this.vScrollBar.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Right)));
			this.vScrollBar.Location = new System.Drawing.Point(897, 42);
			this.vScrollBar.Name = "vScrollBar";
			this.vScrollBar.Size = new System.Drawing.Size(17, 484);
			this.vScrollBar.TabIndex = 1;
			// 
			// mousePanelControl_Main
			// 
			this.mousePanelControl_Main.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
			this.mousePanelControl_Main.BackColor = System.Drawing.SystemColors.AppWorkspace;
			this.mousePanelControl_Main.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.mousePanelControl_Main.Location = new System.Drawing.Point(0, 42);
			this.mousePanelControl_Main.Margin = new System.Windows.Forms.Padding(0);
			this.mousePanelControl_Main.MoveChildControls = false;
			this.mousePanelControl_Main.MoveChildControls1Button = false;
			this.mousePanelControl_Main.Name = "mousePanelControl_Main";
			this.mousePanelControl_Main.Opaque = false;
			this.mousePanelControl_Main.Size = new System.Drawing.Size(897, 484);
			this.mousePanelControl_Main.TabIndex = 0;
			// 
			// UCtrl_EcoRenInput
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.Controls.Add(this.vScrollBar);
			this.Controls.Add(this.mousePanelControl_Main);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.Name = "UCtrl_EcoRenInput";
			this.Size = new System.Drawing.Size(914, 526);
			this.ResumeLayout(false);

		}

		#endregion

		private EciRecPanel mousePanelControl_Main;
		private System.Windows.Forms.VScrollBar vScrollBar;
	}
}
