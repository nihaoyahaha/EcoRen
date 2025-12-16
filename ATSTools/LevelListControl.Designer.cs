namespace ATSTools
{
	partial class LevelListControl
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
			this.components = new System.ComponentModel.Container();
			this.comboBox_LevelList = new System.Windows.Forms.ComboBox();
			this.button_add = new System.Windows.Forms.Button();
			this.button_modify = new System.Windows.Forms.Button();
			this.button_delete = new System.Windows.Forms.Button();
			this.toolTip_add = new System.Windows.Forms.ToolTip(this.components);
			this.SuspendLayout();
			// 
			// comboBox_LevelList
			// 
			this.comboBox_LevelList.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
			this.comboBox_LevelList.DrawMode = System.Windows.Forms.DrawMode.OwnerDrawFixed;
			this.comboBox_LevelList.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
			this.comboBox_LevelList.FormattingEnabled = true;
			this.comboBox_LevelList.Location = new System.Drawing.Point(0, 0);
			this.comboBox_LevelList.Margin = new System.Windows.Forms.Padding(0);
			this.comboBox_LevelList.Name = "comboBox_LevelList";
			this.comboBox_LevelList.Size = new System.Drawing.Size(114, 24);
			this.comboBox_LevelList.TabIndex = 0;
			this.toolTip_add.SetToolTip(this.comboBox_LevelList, "レベルリストの選択");
			this.comboBox_LevelList.DrawItem += new System.Windows.Forms.DrawItemEventHandler(this.comboBox_LevelList_DrawItem);
			this.comboBox_LevelList.SelectedIndexChanged += new System.EventHandler(this.comboBox_LevelList_SelectedIndexChanged);
			// 
			// button_add
			// 
			this.button_add.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
			this.button_add.Location = new System.Drawing.Point(42, 24);
			this.button_add.Margin = new System.Windows.Forms.Padding(0);
			this.button_add.Name = "button_add";
			this.button_add.Size = new System.Drawing.Size(24, 24);
			this.button_add.TabIndex = 1;
			this.button_add.TabStop = false;
			this.toolTip_add.SetToolTip(this.button_add, "リストの追加");
			this.button_add.UseVisualStyleBackColor = true;
			this.button_add.Click += new System.EventHandler(this.button_add_Click);
			// 
			// button_modify
			// 
			this.button_modify.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
			this.button_modify.Location = new System.Drawing.Point(66, 24);
			this.button_modify.Margin = new System.Windows.Forms.Padding(0);
			this.button_modify.Name = "button_modify";
			this.button_modify.Size = new System.Drawing.Size(24, 24);
			this.button_modify.TabIndex = 2;
			this.button_modify.TabStop = false;
			this.toolTip_add.SetToolTip(this.button_modify, "既存のリストの編集");
			this.button_modify.UseVisualStyleBackColor = true;
			this.button_modify.Click += new System.EventHandler(this.button_modify_Click);
			// 
			// button_delete
			// 
			this.button_delete.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
			this.button_delete.Location = new System.Drawing.Point(90, 24);
			this.button_delete.Margin = new System.Windows.Forms.Padding(0);
			this.button_delete.Name = "button_delete";
			this.button_delete.Size = new System.Drawing.Size(24, 24);
			this.button_delete.TabIndex = 3;
			this.button_delete.TabStop = false;
			this.toolTip_add.SetToolTip(this.button_delete, "既存のリストの削除");
			this.button_delete.UseVisualStyleBackColor = true;
			this.button_delete.Click += new System.EventHandler(this.button_delete_Click);
			// 
			// toolTip_add
			// 
			this.toolTip_add.OwnerDraw = true;
			this.toolTip_add.UseAnimation = false;
			this.toolTip_add.UseFading = false;
			this.toolTip_add.Draw += new System.Windows.Forms.DrawToolTipEventHandler(this.toolTip_add_Draw);
			// 
			// LevelListControl
			// 
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.Controls.Add(this.button_delete);
			this.Controls.Add(this.button_modify);
			this.Controls.Add(this.button_add);
			this.Controls.Add(this.comboBox_LevelList);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.Margin = new System.Windows.Forms.Padding(4);
			this.Name = "LevelListControl";
			this.Size = new System.Drawing.Size(114, 48);
			this.Load += new System.EventHandler(this.LevelListControl_Load);
			this.ResumeLayout(false);

		}

		#endregion

		private System.Windows.Forms.ComboBox comboBox_LevelList;
		private System.Windows.Forms.Button button_add;
		private System.Windows.Forms.Button button_modify;
		private System.Windows.Forms.Button button_delete;
		private System.Windows.Forms.ToolTip toolTip_add;
	}
}
