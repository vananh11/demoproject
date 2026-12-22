namespace WinFormsApp2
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
      System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form1));
      button1 = new Button();
      fpSpread2 = new FarPoint.Win.Spread.FpSpread(FarPoint.Win.Spread.LegacyBehaviors.None, resources.GetObject("resource1"));
      fpSpread2_Sheet1 = fpSpread2.GetSheet(0);
      button2 = new Button();
      ((System.ComponentModel.ISupportInitialize)fpSpread2).BeginInit();
      SuspendLayout();
      // 
      // button1
      // 
      button1.Location = new Point(955, 34);
      button1.Name = "button1";
      button1.Size = new Size(189, 23);
      button1.TabIndex = 1;
      button1.Text = "button1";
      button1.UseVisualStyleBackColor = true;
      button1.Click += button1_Click;
      // 
      // fpSpread2
      // 
      fpSpread2.AccessibleDescription = "";
      fpSpread2.Font = new Font("Calibri", 11F);
      fpSpread2.Location = new Point(11, 10);
      fpSpread2.Name = "fpSpread2";
      fpSpread2.Size = new Size(938, 458);
      fpSpread2.TabIndex = 2;
      // 
      // button2
      // 
      button2.Location = new Point(959, 94);
      button2.Name = "button2";
      button2.Size = new Size(131, 23);
      button2.TabIndex = 3;
      button2.Text = "button2";
      button2.UseVisualStyleBackColor = true;
      button2.Click += button2_Click;
      // 
      // Form1
      // 
      AutoScaleDimensions = new SizeF(7F, 15F);
      AutoScaleMode = AutoScaleMode.Font;
      ClientSize = new Size(1115, 480);
      Controls.Add(button2);
      Controls.Add(fpSpread2);
      Controls.Add(button1);
      Name = "Form1";
      Text = "Form1";
      Load += Form1_Load;
      ((System.ComponentModel.ISupportInitialize)fpSpread2).EndInit();
      ResumeLayout(false);
    }

    #endregion
    private Button button1;
    private FarPoint.Win.Spread.FpSpread fpSpread2;
    private FarPoint.Win.Spread.SheetView fpSpread2_Sheet1;
    private Button button2;
  }
}
