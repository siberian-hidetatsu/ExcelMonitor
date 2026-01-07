namespace ExcelMonitor
{
	partial class ExcelMonitorForm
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

		#region Windows フォーム デザイナーで生成されたコード

		/// <summary>
		/// デザイナー サポートに必要なメソッドです。このメソッドの内容を
		/// コード エディターで変更しないでください。
		/// </summary>
		private void InitializeComponent()
		{
			this.textBoxExcelFile = new System.Windows.Forms.TextBox();
			this.buttonStart = new System.Windows.Forms.Button();
			this.textBoxMessages = new System.Windows.Forms.TextBox();
			this.label1 = new System.Windows.Forms.Label();
			this.label2 = new System.Windows.Forms.Label();
			this.textBoxStartOption = new System.Windows.Forms.TextBox();
			this.SuspendLayout();
			// 
			// textBoxExcelFile
			// 
			this.textBoxExcelFile.Location = new System.Drawing.Point(124, 13);
			this.textBoxExcelFile.Margin = new System.Windows.Forms.Padding(4);
			this.textBoxExcelFile.Name = "textBoxExcelFile";
			this.textBoxExcelFile.Size = new System.Drawing.Size(346, 24);
			this.textBoxExcelFile.TabIndex = 1;
			// 
			// buttonStart
			// 
			this.buttonStart.Location = new System.Drawing.Point(491, 10);
			this.buttonStart.Margin = new System.Windows.Forms.Padding(4);
			this.buttonStart.Name = "buttonStart";
			this.buttonStart.Size = new System.Drawing.Size(94, 64);
			this.buttonStart.TabIndex = 4;
			this.buttonStart.Text = "開始";
			this.buttonStart.UseVisualStyleBackColor = true;
			this.buttonStart.Click += new System.EventHandler(this.ButtonStart_Click);
			// 
			// textBoxMessages
			// 
			this.textBoxMessages.Location = new System.Drawing.Point(13, 92);
			this.textBoxMessages.Margin = new System.Windows.Forms.Padding(4);
			this.textBoxMessages.Multiline = true;
			this.textBoxMessages.Name = "textBoxMessages";
			this.textBoxMessages.ScrollBars = System.Windows.Forms.ScrollBars.Both;
			this.textBoxMessages.Size = new System.Drawing.Size(572, 208);
			this.textBoxMessages.TabIndex = 5;
			this.textBoxMessages.WordWrap = false;
			// 
			// label1
			// 
			this.label1.AutoSize = true;
			this.label1.Location = new System.Drawing.Point(12, 16);
			this.label1.Name = "label1";
			this.label1.Size = new System.Drawing.Size(86, 17);
			this.label1.TabIndex = 0;
			this.label1.Text = "Excel ファイル";
			// 
			// label2
			// 
			this.label2.AutoSize = true;
			this.label2.Location = new System.Drawing.Point(12, 53);
			this.label2.Name = "label2";
			this.label2.Size = new System.Drawing.Size(58, 17);
			this.label2.TabIndex = 2;
			this.label2.Text = "オプション";
			// 
			// textBoxStartOption
			// 
			this.textBoxStartOption.Location = new System.Drawing.Point(124, 50);
			this.textBoxStartOption.Name = "textBoxStartOption";
			this.textBoxStartOption.Size = new System.Drawing.Size(156, 24);
			this.textBoxStartOption.TabIndex = 3;
			// 
			// ExcelMonitorForm
			// 
			this.AcceptButton = this.buttonStart;
			this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
			this.ClientSize = new System.Drawing.Size(598, 313);
			this.Controls.Add(this.textBoxStartOption);
			this.Controls.Add(this.label2);
			this.Controls.Add(this.label1);
			this.Controls.Add(this.buttonStart);
			this.Controls.Add(this.textBoxMessages);
			this.Controls.Add(this.textBoxExcelFile);
			this.Font = new System.Drawing.Font("Arial", 10.8F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
			this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedDialog;
			this.Margin = new System.Windows.Forms.Padding(4);
			this.MaximizeBox = false;
			this.MinimizeBox = false;
			this.Name = "ExcelMonitorForm";
			this.Text = "Excel Monitor Form";
			this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.ExcelMonitorForm_FormClosing);
			this.ResumeLayout(false);
			this.PerformLayout();

		}

		#endregion

		private System.Windows.Forms.TextBox textBoxExcelFile;
		private System.Windows.Forms.Button buttonStart;
		private System.Windows.Forms.TextBox textBoxMessages;
		private System.Windows.Forms.Label label1;
		private System.Windows.Forms.Label label2;
		private System.Windows.Forms.TextBox textBoxStartOption;
	}
}

