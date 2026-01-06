using System.Drawing;
using System.Windows.Forms;

namespace XlsToJsonTool
{
    partial class Form1
    {
        /// <summary>
        ///  Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        ///  Clean up any resources being used.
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
        ///  Required method for Designer support - do not modify
        ///  the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            this.lblXlsxFile = new Label();
            this.txtXlsxPath = new TextBox();
            this.btnBrowse = new Button();
            this.grpColumnRange = new GroupBox();
            this.lblEndCol = new Label();
            this.txtEndCol = new TextBox();
            this.lblStartCol = new Label();
            this.txtStartCol = new TextBox();
            this.btnConvert = new Button();
            this.lblHint = new Label();
            this.lblStatus = new Label();
            this.chkWriteIndented = new CheckBox();
            this.grpColumnRange.SuspendLayout();
            this.SuspendLayout();
            // 
            // lblXlsxFile
            // 
            this.lblXlsxFile.AutoSize = true;
            this.lblXlsxFile.Location = new Point(12, 18);
            this.lblXlsxFile.Name = "lblXlsxFile";
            this.lblXlsxFile.Size = new Size(94, 20);
            this.lblXlsxFile.TabIndex = 0;
            this.lblXlsxFile.Text = "XLSX 文件：";
            // 
            // txtXlsxPath
            // 
            this.txtXlsxPath.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            this.txtXlsxPath.Location = new Point(112, 15);
            this.txtXlsxPath.Name = "txtXlsxPath";
            this.txtXlsxPath.ReadOnly = true;
            this.txtXlsxPath.Size = new Size(526, 27);
            this.txtXlsxPath.TabIndex = 1;
            // 
            // btnBrowse
            // 
            this.btnBrowse.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            this.btnBrowse.Location = new Point(644, 14);
            this.btnBrowse.Name = "btnBrowse";
            this.btnBrowse.Size = new Size(94, 29);
            this.btnBrowse.TabIndex = 2;
            this.btnBrowse.Text = "选择...";
            this.btnBrowse.UseVisualStyleBackColor = true;
            this.btnBrowse.Click += this.btnBrowse_Click;
            // 
            // grpColumnRange
            // 
            this.grpColumnRange.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            this.grpColumnRange.Controls.Add(this.lblEndCol);
            this.grpColumnRange.Controls.Add(this.txtEndCol);
            this.grpColumnRange.Controls.Add(this.lblStartCol);
            this.grpColumnRange.Controls.Add(this.txtStartCol);
            this.grpColumnRange.Location = new Point(12, 60);
            this.grpColumnRange.Name = "grpColumnRange";
            this.grpColumnRange.Size = new Size(726, 75);
            this.grpColumnRange.TabIndex = 3;
            this.grpColumnRange.TabStop = false;
            this.grpColumnRange.Text = "列范围（支持 A / 1 这种格式）";
            // 
            // lblEndCol
            // 
            this.lblEndCol.AutoSize = true;
            this.lblEndCol.Location = new Point(350, 33);
            this.lblEndCol.Name = "lblEndCol";
            this.lblEndCol.Size = new Size(69, 20);
            this.lblEndCol.TabIndex = 2;
            this.lblEndCol.Text = "结束列：";
            // 
            // txtEndCol
            // 
            this.txtEndCol.Location = new Point(425, 30);
            this.txtEndCol.Name = "txtEndCol";
            this.txtEndCol.Size = new Size(80, 27);
            this.txtEndCol.TabIndex = 3;
            this.txtEndCol.Text = "B";
            // 
            // lblStartCol
            // 
            this.lblStartCol.AutoSize = true;
            this.lblStartCol.Location = new Point(16, 33);
            this.lblStartCol.Name = "lblStartCol";
            this.lblStartCol.Size = new Size(69, 20);
            this.lblStartCol.TabIndex = 0;
            this.lblStartCol.Text = "开始列：";
            // 
            // txtStartCol
            // 
            this.txtStartCol.Location = new Point(91, 30);
            this.txtStartCol.Name = "txtStartCol";
            this.txtStartCol.Size = new Size(80, 27);
            this.txtStartCol.TabIndex = 1;
            this.txtStartCol.Text = "A";
            // 
            // chkWriteIndented
            // 
            this.chkWriteIndented.AutoSize = true;
            this.chkWriteIndented.Checked = true;
            this.chkWriteIndented.CheckState = CheckState.Checked;
            this.chkWriteIndented.Location = new Point(12, 145);
            this.chkWriteIndented.Name = "chkWriteIndented";
            this.chkWriteIndented.Size = new Size(160, 24);
            this.chkWriteIndented.TabIndex = 4;
            this.chkWriteIndented.Text = "JSON 成员内部换行";
            this.chkWriteIndented.UseVisualStyleBackColor = true;
            // 
            // btnConvert
            // 
            this.btnConvert.Anchor = AnchorStyles.Top | AnchorStyles.Left;
            this.btnConvert.Location = new Point(12, 180);
            this.btnConvert.Name = "btnConvert";
            this.btnConvert.Size = new Size(140, 36);
            this.btnConvert.TabIndex = 5;
            this.btnConvert.Text = "转换为 JSON";
            this.btnConvert.UseVisualStyleBackColor = true;
            this.btnConvert.Click += this.btnConvert_Click;
            // 
            // lblHint
            // 
            this.lblHint.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            this.lblHint.Location = new Point(168, 180);
            this.lblHint.Name = "lblHint";
            this.lblHint.Size = new Size(570, 36);
            this.lblHint.TabIndex = 6;
            this.lblHint.Text = "说明：第一行作为字段名；从第二行开始读取；当“选定列范围内整行都为空”时停止。";
            this.lblHint.TextAlign = ContentAlignment.MiddleLeft;
            // 
            // lblStatus
            // 
            this.lblStatus.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            this.lblStatus.Location = new Point(12, 230);
            this.lblStatus.Name = "lblStatus";
            this.lblStatus.Size = new Size(726, 26);
            this.lblStatus.TabIndex = 7;
            this.lblStatus.Text = "状态：等待操作";
            this.lblStatus.TextAlign = ContentAlignment.MiddleLeft;
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new SizeF(8F, 20F);
            this.AutoScaleMode = AutoScaleMode.Font;
            this.ClientSize = new Size(750, 280);
            this.Controls.Add(this.chkWriteIndented);
            this.Controls.Add(this.lblStatus);
            this.Controls.Add(this.lblHint);
            this.Controls.Add(this.btnConvert);
            this.Controls.Add(this.grpColumnRange);
            this.Controls.Add(this.btnBrowse);
            this.Controls.Add(this.txtXlsxPath);
            this.Controls.Add(this.lblXlsxFile);
            this.FormBorderStyle = FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;
            this.Name = "Form1";
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Text = "XLSX 转 JSON 工具";
            this.grpColumnRange.ResumeLayout(false);
            this.grpColumnRange.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();
        }

        #endregion

        private Label lblXlsxFile;
        private TextBox txtXlsxPath;
        private Button btnBrowse;
        private GroupBox grpColumnRange;
        private Label lblEndCol;
        private TextBox txtEndCol;
        private Label lblStartCol;
        private TextBox txtStartCol;
        private CheckBox chkWriteIndented;
        private Button btnConvert;
        private Label lblHint;
        private Label lblStatus;
    }
}
