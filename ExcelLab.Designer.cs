namespace ExcelLab
{
    partial class ExcelLab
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
            tbFilePath = new TextBox();
            lbFilePath = new Label();
            btFilePathChange = new Button();
            btFilePathRead = new Button();
            SuspendLayout();
            // 
            // tbFilePath
            // 
            tbFilePath.Location = new Point(12, 32);
            tbFilePath.Name = "tbFilePath";
            tbFilePath.Size = new Size(576, 27);
            tbFilePath.TabIndex = 0;
            tbFilePath.Text = "C:\\Temp\\WSZYSTKIE DANE.xlsm";
            // 
            // lbFilePath
            // 
            lbFilePath.AutoSize = true;
            lbFilePath.Location = new Point(12, 9);
            lbFilePath.Name = "lbFilePath";
            lbFilePath.Size = new Size(116, 20);
            lbFilePath.TabIndex = 1;
            lbFilePath.Text = "Ścieżka do pliku";
            // 
            // btFilePathChange
            // 
            btFilePathChange.Location = new Point(694, 32);
            btFilePathChange.Name = "btFilePathChange";
            btFilePathChange.Size = new Size(94, 29);
            btFilePathChange.TabIndex = 2;
            btFilePathChange.Text = "Zmień";
            btFilePathChange.UseVisualStyleBackColor = true;
            btFilePathChange.Click += btFilePathChange_Click;
            // 
            // btFilePathRead
            // 
            btFilePathRead.Location = new Point(594, 32);
            btFilePathRead.Name = "btFilePathRead";
            btFilePathRead.Size = new Size(94, 29);
            btFilePathRead.TabIndex = 3;
            btFilePathRead.Text = "Wczytaj";
            btFilePathRead.UseVisualStyleBackColor = true;
            btFilePathRead.Click += btFilePathRead_Click;
            // 
            // ExcelLab
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(800, 450);
            Controls.Add(btFilePathRead);
            Controls.Add(btFilePathChange);
            Controls.Add(lbFilePath);
            Controls.Add(tbFilePath);
            Name = "ExcelLab";
            Text = "ExcelLab";
            FormClosing += ExcelLab_FormClosing;
            ResumeLayout(false);
            PerformLayout();
        }

        #endregion

        private TextBox tbFilePath;
        private Label lbFilePath;
        private Button btFilePathChange;
        private Button btFilePathRead;
    }
}
