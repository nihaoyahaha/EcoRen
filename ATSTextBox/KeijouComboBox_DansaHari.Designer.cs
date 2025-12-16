namespace ATSTextBox
{
	partial class KeijouComboBox_DansaHari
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
			this.comboBox_Keijou = new System.Windows.Forms.ComboBox();
			this.SuspendLayout();
			// 
			// comboBox_Keijou
			// 
			this.comboBox_Keijou.Dock = System.Windows.Forms.DockStyle.Fill;
			this.comboBox_Keijou.DrawMode = System.Windows.Forms.DrawMode.OwnerDrawFixed;
			this.comboBox_Keijou.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
			this.comboBox_Keijou.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
			this.comboBox_Keijou.FormattingEnabled = true;
			this.comboBox_Keijou.Location = new System.Drawing.Point(0, 0);
			this.comboBox_Keijou.Name = "comboBox_Keijou";
			this.comboBox_Keijou.Size = new System.Drawing.Size(96, 24);
			this.comboBox_Keijou.TabIndex = 0;
			this.comboBox_Keijou.DrawItem += new System.Windows.Forms.DrawItemEventHandler(this.comboBox_Keijou_DrawItem);
			this.comboBox_Keijou.SelectedIndexChanged += new System.EventHandler(this.comboBox_Keijou_SelectedIndexChanged);
			this.comboBox_Keijou.Enter += new System.EventHandler(this.comboBox_Keijou_Enter);
			// 
			// KeijouComboBox_DansaHari
			// 
			this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
			this.Controls.Add(this.comboBox_Keijou);
			this.Font = new System.Drawing.Font("ＭＳ ゴシック", 16F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Pixel, ((byte)(128)));
			this.Margin = new System.Windows.Forms.Padding(4);
			this.Name = "KeijouComboBox_DansaHari";
			this.Size = new System.Drawing.Size(96, 77);
			this.Load += new System.EventHandler(this.KeijouComboBox_DansaHari_Load);
			this.ResumeLayout(false);

		}

		#endregion

		private System.Windows.Forms.ComboBox comboBox_Keijou;

	}
}
