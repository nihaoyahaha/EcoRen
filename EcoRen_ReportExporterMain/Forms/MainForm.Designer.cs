namespace EcoRen_ReportExporterMain
{
	partial class MainForm
	{
		/// <summary>
		/// Required designer variable.
		/// </summary>
		private System.ComponentModel.IContainer components = null;

		/// <summary>
		/// Clean up any resources being used.
		/// </summary>
		/// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
		protected override void Dispose(bool disposing)
		{
			if (disposing && (components != null))
			{
				components.Dispose();
			}
			base.Dispose(disposing);
		}

		#region Windows Form Designer generated code

		/// <summary>
		/// Required method for Designer support - do not modify
		/// the contents of this method with the code editor.
		/// </summary>
		private void InitializeComponent()
		{
			this.menuStrip_Main = new System.Windows.Forms.MenuStrip();
			this.ファイルToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
			this.ToolStripMenuItem_New = new System.Windows.Forms.ToolStripMenuItem();
			this.ToolStripMenuItem_ReadCsv = new System.Windows.Forms.ToolStripMenuItem();
			this.ToolStripMenuItem_SaveToCsv = new System.Windows.Forms.ToolStripMenuItem();
			this.ToolStripMenuItem_End = new System.Windows.Forms.ToolStripMenuItem();
			this.ツールToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
			this.ToolStripMenuItem_SelectProduct = new System.Windows.Forms.ToolStripMenuItem();
			this.ToolStripMenuItem_ExportReport = new System.Windows.Forms.ToolStripMenuItem();
			this.uCtrl_EcoRenInput = new EcoRenInputGui.DataInput.UCtrl_EcoRenInput();
			this.ToolStripMenuItem_InitDataFolder = new System.Windows.Forms.ToolStripMenuItem();
			this.menuStrip_Main.SuspendLayout();
			this.SuspendLayout();
			// 
			// menuStrip_Main
			// 
			this.menuStrip_Main.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.ファイルToolStripMenuItem,
            this.ツールToolStripMenuItem});
			this.menuStrip_Main.Location = new System.Drawing.Point(0, 0);
			this.menuStrip_Main.Name = "menuStrip_Main";
			this.menuStrip_Main.Size = new System.Drawing.Size(997, 24);
			this.menuStrip_Main.TabIndex = 0;
			this.menuStrip_Main.Text = "menuStrip1";
			// 
			// ファイルToolStripMenuItem
			// 
			this.ファイルToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.ToolStripMenuItem_New,
            this.ToolStripMenuItem_ReadCsv,
            this.ToolStripMenuItem_SaveToCsv,
            this.ToolStripMenuItem_End});
			this.ファイルToolStripMenuItem.Name = "ファイルToolStripMenuItem";
			this.ファイルToolStripMenuItem.Size = new System.Drawing.Size(53, 20);
			this.ファイルToolStripMenuItem.Text = "ファイル";
			// 
			// ToolStripMenuItem_New
			// 
			this.ToolStripMenuItem_New.Name = "ToolStripMenuItem_New";
			this.ToolStripMenuItem_New.Size = new System.Drawing.Size(180, 22);
			this.ToolStripMenuItem_New.Text = "新規作成";
			this.ToolStripMenuItem_New.Click += new System.EventHandler(this.ToolStripMenuItem_New_Click);
			// 
			// ToolStripMenuItem_ReadCsv
			// 
			this.ToolStripMenuItem_ReadCsv.Name = "ToolStripMenuItem_ReadCsv";
			this.ToolStripMenuItem_ReadCsv.Size = new System.Drawing.Size(180, 22);
			this.ToolStripMenuItem_ReadCsv.Text = "エコレンデータ取込";
			this.ToolStripMenuItem_ReadCsv.Click += new System.EventHandler(this.ToolStripMenuItem_ReadCsv_Click);
			// 
			// ToolStripMenuItem_SaveToCsv
			// 
			this.ToolStripMenuItem_SaveToCsv.Name = "ToolStripMenuItem_SaveToCsv";
			this.ToolStripMenuItem_SaveToCsv.Size = new System.Drawing.Size(180, 22);
			this.ToolStripMenuItem_SaveToCsv.Text = "保存";
			this.ToolStripMenuItem_SaveToCsv.Click += new System.EventHandler(this.ToolStripMenuItem_SaveToCsv_Click);
			// 
			// ToolStripMenuItem_End
			// 
			this.ToolStripMenuItem_End.Name = "ToolStripMenuItem_End";
			this.ToolStripMenuItem_End.Size = new System.Drawing.Size(180, 22);
			this.ToolStripMenuItem_End.Text = "終了";
			this.ToolStripMenuItem_End.Click += new System.EventHandler(this.ToolStripMenuItem_End_Click);
			// 
			// ツールToolStripMenuItem
			// 
			this.ツールToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.ToolStripMenuItem_InitDataFolder,
            this.ToolStripMenuItem_SelectProduct,
            this.ToolStripMenuItem_ExportReport});
			this.ツールToolStripMenuItem.Name = "ツールToolStripMenuItem";
			this.ツールToolStripMenuItem.Size = new System.Drawing.Size(46, 20);
			this.ツールToolStripMenuItem.Text = "ツール";
			// 
			// ToolStripMenuItem_SelectProduct
			// 
			this.ToolStripMenuItem_SelectProduct.Name = "ToolStripMenuItem_SelectProduct";
			this.ToolStripMenuItem_SelectProduct.Size = new System.Drawing.Size(180, 22);
			this.ToolStripMenuItem_SelectProduct.Text = "積算toエコレン";
			this.ToolStripMenuItem_SelectProduct.Click += new System.EventHandler(this.ToolStripMenuItem_SelectProduct_Click);
			// 
			// ToolStripMenuItem_ExportReport
			// 
			this.ToolStripMenuItem_ExportReport.Name = "ToolStripMenuItem_ExportReport";
			this.ToolStripMenuItem_ExportReport.Size = new System.Drawing.Size(180, 22);
			this.ToolStripMenuItem_ExportReport.Text = "帳票作成";
			this.ToolStripMenuItem_ExportReport.Click += new System.EventHandler(this.ToolStripMenuItem_ExportReport_Click);
			// 
			// uCtrl_EcoRenInput
			// 
			this.uCtrl_EcoRenInput.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
			this.uCtrl_EcoRenInput.Font = new System.Drawing.Font("ＭＳ ゴシック", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.uCtrl_EcoRenInput.Location = new System.Drawing.Point(0, 27);
			this.uCtrl_EcoRenInput.Name = "uCtrl_EcoRenInput";
			this.uCtrl_EcoRenInput.Size = new System.Drawing.Size(997, 497);
			this.uCtrl_EcoRenInput.TabIndex = 1;
			// 
			// ToolStripMenuItem_InitDataFolder
			// 
			this.ToolStripMenuItem_InitDataFolder.Name = "ToolStripMenuItem_InitDataFolder";
			this.ToolStripMenuItem_InitDataFolder.Size = new System.Drawing.Size(180, 22);
			this.ToolStripMenuItem_InitDataFolder.Text = "初期設定";
			this.ToolStripMenuItem_InitDataFolder.Click += new System.EventHandler(this.ToolStripMenuItem_InitDataFolder_Click);
			// 
			// MainForm
			// 
			this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 12F);
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
			this.ClientSize = new System.Drawing.Size(997, 525);
			this.Controls.Add(this.uCtrl_EcoRenInput);
			this.Controls.Add(this.menuStrip_Main);
			this.IsMdiContainer = true;
			this.MainMenuStrip = this.menuStrip_Main;
			this.Name = "MainForm";
			this.ShowIcon = false;
			this.Text = "エコレンシステム";
			this.Load += new System.EventHandler(this.MainForm_Load);
			this.menuStrip_Main.ResumeLayout(false);
			this.menuStrip_Main.PerformLayout();
			this.ResumeLayout(false);
			this.PerformLayout();

		}

		#endregion

		private System.Windows.Forms.MenuStrip menuStrip_Main;
		private System.Windows.Forms.ToolStripMenuItem ファイルToolStripMenuItem;
		private System.Windows.Forms.ToolStripMenuItem ToolStripMenuItem_New;
		private System.Windows.Forms.ToolStripMenuItem ToolStripMenuItem_SaveToCsv;
		private System.Windows.Forms.ToolStripMenuItem ToolStripMenuItem_End;
		private System.Windows.Forms.ToolStripMenuItem ツールToolStripMenuItem;
		private System.Windows.Forms.ToolStripMenuItem ToolStripMenuItem_SelectProduct;
		private System.Windows.Forms.ToolStripMenuItem ToolStripMenuItem_ExportReport;
		private EcoRenInputGui.DataInput.UCtrl_EcoRenInput uCtrl_EcoRenInput;
		private System.Windows.Forms.ToolStripMenuItem ToolStripMenuItem_ReadCsv;
		private System.Windows.Forms.ToolStripMenuItem ToolStripMenuItem_InitDataFolder;
	}
}