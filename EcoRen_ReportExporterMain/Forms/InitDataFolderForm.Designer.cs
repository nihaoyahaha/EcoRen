namespace EcoRen_ReportExporterMain
{
	partial class InitDataFolderForm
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
			this.label1 = new System.Windows.Forms.Label();
			this.txt_DataRootFolder = new System.Windows.Forms.TextBox();
			this.button_DataRootFolder = new System.Windows.Forms.Button();
			this.button_Cancel = new System.Windows.Forms.Button();
			this.button_OK = new System.Windows.Forms.Button();
			this.folderBrowserDialog = new System.Windows.Forms.FolderBrowserDialog();
			this.tabControl = new System.Windows.Forms.TabControl();
			this.tabPage_Folder = new System.Windows.Forms.TabPage();
			this.tabPage_Setting = new System.Windows.Forms.TabPage();
			this.btn_Settings_Cancel = new System.Windows.Forms.Button();
			this.btn_Settings_OK = new System.Windows.Forms.Button();
			this.txt_NormalFloor = new System.Windows.Forms.TextBox();
			this.txt_Foundation = new System.Windows.Forms.TextBox();
			this.label3 = new System.Windows.Forms.Label();
			this.label2 = new System.Windows.Forms.Label();
			this.tabPage_NewProduct = new System.Windows.Forms.TabPage();
			this.txt_ProductName = new System.Windows.Forms.TextBox();
			this.txt_ProductCode = new System.Windows.Forms.TextBox();
			this.label4 = new System.Windows.Forms.Label();
			this.label5 = new System.Windows.Forms.Label();
			this.btn_NewProduct_Cancel = new System.Windows.Forms.Button();
			this.btn_NewProduct_Ok = new System.Windows.Forms.Button();
			this.tabControl.SuspendLayout();
			this.tabPage_Folder.SuspendLayout();
			this.tabPage_Setting.SuspendLayout();
			this.tabPage_NewProduct.SuspendLayout();
			this.SuspendLayout();
			// 
			// label1
			// 
			this.label1.AutoSize = true;
			this.label1.Location = new System.Drawing.Point(3, 7);
			this.label1.Name = "label1";
			this.label1.Size = new System.Drawing.Size(107, 16);
			this.label1.TabIndex = 1;
			this.label1.Text = "データフォルダ";
			// 
			// txt_DataRootFolder
			// 
			this.txt_DataRootFolder.Location = new System.Drawing.Point(6, 27);
			this.txt_DataRootFolder.Name = "txt_DataRootFolder";
			this.txt_DataRootFolder.Size = new System.Drawing.Size(524, 23);
			this.txt_DataRootFolder.TabIndex = 0;
			this.txt_DataRootFolder.TextChanged += new System.EventHandler(this.txt_DataRootFolder_TextChanged);
			// 
			// button_DataRootFolder
			// 
			this.button_DataRootFolder.Location = new System.Drawing.Point(536, 27);
			this.button_DataRootFolder.Name = "button_DataRootFolder";
			this.button_DataRootFolder.Size = new System.Drawing.Size(48, 23);
			this.button_DataRootFolder.TabIndex = 1;
			this.button_DataRootFolder.Text = "参照";
			this.button_DataRootFolder.UseVisualStyleBackColor = true;
			this.button_DataRootFolder.Click += new System.EventHandler(this.button_DataRootFolder_Click);
			// 
			// button_Cancel
			// 
			this.button_Cancel.Location = new System.Drawing.Point(472, 94);
			this.button_Cancel.Name = "button_Cancel";
			this.button_Cancel.Size = new System.Drawing.Size(112, 30);
			this.button_Cancel.TabIndex = 3;
			this.button_Cancel.Text = "キャンセル";
			this.button_Cancel.UseVisualStyleBackColor = true;
			this.button_Cancel.Click += new System.EventHandler(this.button_Cancel_Click);
			// 
			// button_OK
			// 
			this.button_OK.Location = new System.Drawing.Point(354, 94);
			this.button_OK.Name = "button_OK";
			this.button_OK.Size = new System.Drawing.Size(112, 30);
			this.button_OK.TabIndex = 2;
			this.button_OK.Text = "OK";
			this.button_OK.UseVisualStyleBackColor = true;
			this.button_OK.Click += new System.EventHandler(this.button_OK_Click);
			// 
			// tabControl
			// 
			this.tabControl.Controls.Add(this.tabPage_Folder);
			this.tabControl.Controls.Add(this.tabPage_Setting);
			this.tabControl.Controls.Add(this.tabPage_NewProduct);
			this.tabControl.Location = new System.Drawing.Point(14, 7);
			this.tabControl.Name = "tabControl";
			this.tabControl.SelectedIndex = 0;
			this.tabControl.Size = new System.Drawing.Size(667, 165);
			this.tabControl.TabIndex = 10;
			// 
			// tabPage_Folder
			// 
			this.tabPage_Folder.BackColor = System.Drawing.SystemColors.Control;
			this.tabPage_Folder.Controls.Add(this.txt_DataRootFolder);
			this.tabPage_Folder.Controls.Add(this.button_Cancel);
			this.tabPage_Folder.Controls.Add(this.label1);
			this.tabPage_Folder.Controls.Add(this.button_OK);
			this.tabPage_Folder.Controls.Add(this.button_DataRootFolder);
			this.tabPage_Folder.Location = new System.Drawing.Point(4, 26);
			this.tabPage_Folder.Name = "tabPage_Folder";
			this.tabPage_Folder.Padding = new System.Windows.Forms.Padding(3);
			this.tabPage_Folder.Size = new System.Drawing.Size(659, 135);
			this.tabPage_Folder.TabIndex = 0;
			this.tabPage_Folder.Text = "フォルダ設定";
			// 
			// tabPage_Setting
			// 
			this.tabPage_Setting.BackColor = System.Drawing.SystemColors.Control;
			this.tabPage_Setting.Controls.Add(this.btn_Settings_Cancel);
			this.tabPage_Setting.Controls.Add(this.btn_Settings_OK);
			this.tabPage_Setting.Controls.Add(this.txt_NormalFloor);
			this.tabPage_Setting.Controls.Add(this.txt_Foundation);
			this.tabPage_Setting.Controls.Add(this.label3);
			this.tabPage_Setting.Controls.Add(this.label2);
			this.tabPage_Setting.Location = new System.Drawing.Point(4, 26);
			this.tabPage_Setting.Name = "tabPage_Setting";
			this.tabPage_Setting.Padding = new System.Windows.Forms.Padding(3);
			this.tabPage_Setting.Size = new System.Drawing.Size(659, 135);
			this.tabPage_Setting.TabIndex = 1;
			this.tabPage_Setting.Text = "かぶり設定";
			// 
			// btn_Settings_Cancel
			// 
			this.btn_Settings_Cancel.Location = new System.Drawing.Point(541, 99);
			this.btn_Settings_Cancel.Name = "btn_Settings_Cancel";
			this.btn_Settings_Cancel.Size = new System.Drawing.Size(112, 30);
			this.btn_Settings_Cancel.TabIndex = 3;
			this.btn_Settings_Cancel.Text = "キャンセル";
			this.btn_Settings_Cancel.UseVisualStyleBackColor = true;
			this.btn_Settings_Cancel.Click += new System.EventHandler(this.btn_Settings_Cancel_Click);
			// 
			// btn_Settings_OK
			// 
			this.btn_Settings_OK.Location = new System.Drawing.Point(423, 99);
			this.btn_Settings_OK.Name = "btn_Settings_OK";
			this.btn_Settings_OK.Size = new System.Drawing.Size(112, 30);
			this.btn_Settings_OK.TabIndex = 2;
			this.btn_Settings_OK.Text = "OK";
			this.btn_Settings_OK.UseVisualStyleBackColor = true;
			this.btn_Settings_OK.Click += new System.EventHandler(this.btn_Settings_OK_Click);
			// 
			// txt_NormalFloor
			// 
			this.txt_NormalFloor.Location = new System.Drawing.Point(91, 51);
			this.txt_NormalFloor.Name = "txt_NormalFloor";
			this.txt_NormalFloor.Size = new System.Drawing.Size(128, 23);
			this.txt_NormalFloor.TabIndex = 1;
			this.txt_NormalFloor.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox_KeyPress);
			// 
			// txt_Foundation
			// 
			this.txt_Foundation.Location = new System.Drawing.Point(91, 22);
			this.txt_Foundation.Name = "txt_Foundation";
			this.txt_Foundation.Size = new System.Drawing.Size(128, 23);
			this.txt_Foundation.TabIndex = 0;
			this.txt_Foundation.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox_KeyPress);
			// 
			// label3
			// 
			this.label3.AutoSize = true;
			this.label3.Location = new System.Drawing.Point(21, 54);
			this.label3.Name = "label3";
			this.label3.Size = new System.Drawing.Size(64, 16);
			this.label3.TabIndex = 2;
			this.label3.Text = "一般階：";
			// 
			// label2
			// 
			this.label2.AutoSize = true;
			this.label2.Location = new System.Drawing.Point(37, 29);
			this.label2.Name = "label2";
			this.label2.Size = new System.Drawing.Size(48, 16);
			this.label2.TabIndex = 2;
			this.label2.Text = "基礎：";
			// 
			// tabPage_NewProduct
			// 
			this.tabPage_NewProduct.BackColor = System.Drawing.SystemColors.Control;
			this.tabPage_NewProduct.Controls.Add(this.btn_NewProduct_Cancel);
			this.tabPage_NewProduct.Controls.Add(this.btn_NewProduct_Ok);
			this.tabPage_NewProduct.Controls.Add(this.txt_ProductName);
			this.tabPage_NewProduct.Controls.Add(this.txt_ProductCode);
			this.tabPage_NewProduct.Controls.Add(this.label4);
			this.tabPage_NewProduct.Controls.Add(this.label5);
			this.tabPage_NewProduct.Location = new System.Drawing.Point(4, 26);
			this.tabPage_NewProduct.Name = "tabPage_NewProduct";
			this.tabPage_NewProduct.Padding = new System.Windows.Forms.Padding(3);
			this.tabPage_NewProduct.Size = new System.Drawing.Size(659, 135);
			this.tabPage_NewProduct.TabIndex = 2;
			this.tabPage_NewProduct.Text = "新規現場設定";
			// 
			// txt_ProductName
			// 
			this.txt_ProductName.Location = new System.Drawing.Point(107, 52);
			this.txt_ProductName.Name = "txt_ProductName";
			this.txt_ProductName.Size = new System.Drawing.Size(509, 23);
			this.txt_ProductName.TabIndex = 4;
			// 
			// txt_ProductCode
			// 
			this.txt_ProductCode.Location = new System.Drawing.Point(107, 23);
			this.txt_ProductCode.Name = "txt_ProductCode";
			this.txt_ProductCode.Size = new System.Drawing.Size(509, 23);
			this.txt_ProductCode.TabIndex = 3;
			this.txt_ProductCode.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
			this.txt_ProductCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox_KeyPress);
			// 
			// label4
			// 
			this.label4.AutoSize = true;
			this.label4.Location = new System.Drawing.Point(21, 52);
			this.label4.Name = "label4";
			this.label4.Size = new System.Drawing.Size(80, 16);
			this.label4.TabIndex = 5;
			this.label4.Text = "現場名称：";
			// 
			// label5
			// 
			this.label5.AutoSize = true;
			this.label5.Location = new System.Drawing.Point(46, 27);
			this.label5.Name = "label5";
			this.label5.Size = new System.Drawing.Size(55, 16);
			this.label5.TabIndex = 6;
			this.label5.Text = "コード：";
			// 
			// btn_NewProduct_Cancel
			// 
			this.btn_NewProduct_Cancel.Location = new System.Drawing.Point(541, 99);
			this.btn_NewProduct_Cancel.Name = "btn_NewProduct_Cancel";
			this.btn_NewProduct_Cancel.Size = new System.Drawing.Size(112, 30);
			this.btn_NewProduct_Cancel.TabIndex = 8;
			this.btn_NewProduct_Cancel.Text = "キャンセル";
			this.btn_NewProduct_Cancel.UseVisualStyleBackColor = true;
			this.btn_NewProduct_Cancel.Click += new System.EventHandler(this.btn_NewProduct_Cancel_Click);
			// 
			// btn_NewProduct_Ok
			// 
			this.btn_NewProduct_Ok.Location = new System.Drawing.Point(423, 99);
			this.btn_NewProduct_Ok.Name = "btn_NewProduct_Ok";
			this.btn_NewProduct_Ok.Size = new System.Drawing.Size(112, 30);
			this.btn_NewProduct_Ok.TabIndex = 7;
			this.btn_NewProduct_Ok.Text = "OK";
			this.btn_NewProduct_Ok.UseVisualStyleBackColor = true;
			this.btn_NewProduct_Ok.Click += new System.EventHandler(this.btn_NewProduct_Ok_Click);
			// 
			// InitDataFolderForm
			// 
			this.AutoScaleDimensions = new System.Drawing.SizeF(9F, 16F);
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
			this.ClientSize = new System.Drawing.Size(693, 184);
			this.Controls.Add(this.tabControl);
			this.Font = new System.Drawing.Font("ＭＳ Ｐゴシック", 12F);
			this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedToolWindow;
			this.Margin = new System.Windows.Forms.Padding(4);
			this.Name = "InitDataFolderForm";
			this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
			this.Text = "初期設定";
			this.Load += new System.EventHandler(this.InitDataFolderForm_Load);
			this.tabControl.ResumeLayout(false);
			this.tabPage_Folder.ResumeLayout(false);
			this.tabPage_Folder.PerformLayout();
			this.tabPage_Setting.ResumeLayout(false);
			this.tabPage_Setting.PerformLayout();
			this.tabPage_NewProduct.ResumeLayout(false);
			this.tabPage_NewProduct.PerformLayout();
			this.ResumeLayout(false);

		}

		#endregion

		private System.Windows.Forms.Label label1;
		private System.Windows.Forms.TextBox txt_DataRootFolder;
		private System.Windows.Forms.Button button_DataRootFolder;
		private System.Windows.Forms.Button button_Cancel;
		private System.Windows.Forms.Button button_OK;
		private System.Windows.Forms.FolderBrowserDialog folderBrowserDialog;
		private System.Windows.Forms.TabControl tabControl;
		private System.Windows.Forms.TabPage tabPage_Folder;
		private System.Windows.Forms.TabPage tabPage_Setting;
		private System.Windows.Forms.Label label2;
		private System.Windows.Forms.Label label3;
		private System.Windows.Forms.Button btn_Settings_Cancel;
		private System.Windows.Forms.Button btn_Settings_OK;
		private System.Windows.Forms.TextBox txt_NormalFloor;
		private System.Windows.Forms.TextBox txt_Foundation;
		private System.Windows.Forms.TabPage tabPage_NewProduct;
		private System.Windows.Forms.TextBox txt_ProductName;
		private System.Windows.Forms.TextBox txt_ProductCode;
		private System.Windows.Forms.Label label4;
		private System.Windows.Forms.Label label5;
		private System.Windows.Forms.Button btn_NewProduct_Cancel;
		private System.Windows.Forms.Button btn_NewProduct_Ok;
	}
}