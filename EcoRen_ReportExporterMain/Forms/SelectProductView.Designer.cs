namespace EcoRen_ReportExporterMain
{
	partial class SelectProductView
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
			this.components = new System.ComponentModel.Container();
			this.listView_Product = new System.Windows.Forms.ListView();
			this.button_OK = new System.Windows.Forms.Button();
			this.button_Cancel = new System.Windows.Forms.Button();
			this.button_Search = new System.Windows.Forms.Button();
			this.toolTip_ProductSelect = new System.Windows.Forms.ToolTip(this.components);
			this.SuspendLayout();
			// 
			// listView_Product
			// 
			this.listView_Product.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
			this.listView_Product.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(255)))), ((int)(((byte)(230)))));
			this.listView_Product.FullRowSelect = true;
			this.listView_Product.HideSelection = false;
			this.listView_Product.Location = new System.Drawing.Point(13, 13);
			this.listView_Product.Margin = new System.Windows.Forms.Padding(4);
			this.listView_Product.MultiSelect = false;
			this.listView_Product.Name = "listView_Product";
			this.listView_Product.Size = new System.Drawing.Size(1150, 723);
			this.listView_Product.TabIndex = 0;
			this.toolTip_ProductSelect.SetToolTip(this.listView_Product, "リスト上で現場コードを入力すると文字は表示されませんが、その項目へ素早くカーソルが移動します。\r\nまた、検索ボタンから検索したい現場コード、もしくは現場名称を入力" +
        "すると探したい現場データにカーソルが移動します。\r\n\r\n検索ボタンから現場名称を入力した場合は、現場名称に含まれる文字を検索できます。\r\nたとえば「（仮称）○△" +
        "商事六本木本社ビル新築工事 A棟」なら「六本木本社ビル」でも検索できます。");
			this.listView_Product.UseCompatibleStateImageBehavior = false;
			this.listView_Product.View = System.Windows.Forms.View.Details;
			this.listView_Product.ColumnClick += new System.Windows.Forms.ColumnClickEventHandler(this.listView_Product_ColumnClick);
			// 
			// button_OK
			// 
			this.button_OK.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
			this.button_OK.Location = new System.Drawing.Point(957, 743);
			this.button_OK.Name = "button_OK";
			this.button_OK.Size = new System.Drawing.Size(100, 30);
			this.button_OK.TabIndex = 1;
			this.button_OK.Text = "決定";
			this.button_OK.UseVisualStyleBackColor = true;
			this.button_OK.Click += new System.EventHandler(this.button_OK_Click);
			// 
			// button_Cancel
			// 
			this.button_Cancel.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Right)));
			this.button_Cancel.Location = new System.Drawing.Point(1063, 743);
			this.button_Cancel.Name = "button_Cancel";
			this.button_Cancel.Size = new System.Drawing.Size(100, 30);
			this.button_Cancel.TabIndex = 2;
			this.button_Cancel.Text = "キャンセル";
			this.button_Cancel.UseVisualStyleBackColor = true;
			this.button_Cancel.Click += new System.EventHandler(this.button_Cancel_Click);
			// 
			// button_Search
			// 
			this.button_Search.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)));
			this.button_Search.Location = new System.Drawing.Point(13, 743);
			this.button_Search.Name = "button_Search";
			this.button_Search.Size = new System.Drawing.Size(73, 30);
			this.button_Search.TabIndex = 3;
			this.button_Search.Text = "検索";
			this.button_Search.UseVisualStyleBackColor = true;
			this.button_Search.Click += new System.EventHandler(this.button_Search_Click);
			// 
			// toolTip_ProductSelect
			// 
			this.toolTip_ProductSelect.AutoPopDelay = 20000;
			this.toolTip_ProductSelect.InitialDelay = 3000;
			this.toolTip_ProductSelect.ReshowDelay = 100;
			// 
			// SelectProductView
			// 
			this.AcceptButton = this.button_OK;
			this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
			this.ClientSize = new System.Drawing.Size(1176, 785);
			this.ControlBox = false;
			this.Controls.Add(this.button_Search);
			this.Controls.Add(this.button_Cancel);
			this.Controls.Add(this.button_OK);
			this.Controls.Add(this.listView_Product);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(128)));
			this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.SizableToolWindow;
			this.Margin = new System.Windows.Forms.Padding(4);
			this.MaximizeBox = false;
			this.MinimizeBox = false;
			this.Name = "SelectProductView";
			this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
			this.Text = "現場データ";
			this.Load += new System.EventHandler(this.ProductView_Load);
			this.ResumeLayout(false);

		}

		#endregion

		private System.Windows.Forms.ListView listView_Product;
		private System.Windows.Forms.Button button_OK;
		private System.Windows.Forms.Button button_Cancel;
		private System.Windows.Forms.Button button_Search;
		private System.Windows.Forms.ToolTip toolTip_ProductSelect;
	}
}