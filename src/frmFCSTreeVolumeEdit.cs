using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Threading;

namespace FIA_Biosum_Manager
{
  public class frmFCSTreeVolumeEdit : Form
  {
        const int COL_ID = 0;
        const int COL_STATE = 4;
        const int COL_SPCD = 8;
        const int COL_DIA = 9;
        const int COL_HT = 10;
        const int COL_ACTUALHT = 11;
        const int COL_VOLLOCGRP = 12;
        const int COL_STATUSCD = 13;
        const int COL_TREECLCD = 14;
        const int COL_CR = 15;
        const int COL_CULL = 16;
        const int COL_ROUGHCULL = 17;
        const int COL_DECAYCD = 18;
        const int COL_BALIVE = 19;
        const int COL_CENTROID_DIA = 20;
        const int COL_CENTROID_DIA_HT_ACTUAL = 21;
        const int COL_CULLFORM = 22;
        const int COL_CULLMSTOP = 23;
        const int COL_HTDMP = 25;
        const int COL_CULL_FLD = 26;
        const int COL_UPPER_DIA = 27;
        const int COL_UPPER_DIA_HT = 28;
        const int COL_WDLDSTEM = 29;
        const int COL_DIAHTCD = 30;
        const int COL_STANDING_DEAD_CD = 31;
        const int COL_ECOSUBCD = 32;
        const int COL_STDORGCD = 33;

        private Dictionary<int, string> selectedRow = new Dictionary<int, string>();

    private System.Windows.Forms.Button btnTreeVolBatch;
    private System.Windows.Forms.Panel panel1;
    private System.Windows.Forms.GroupBox groupBox1;
    private System.Windows.Forms.GroupBox groupBox2;
    private System.Windows.Forms.Label label7;
    private System.Windows.Forms.TextBox txtDbh;
    private System.Windows.Forms.Label label6;
    private System.Windows.Forms.TextBox txtSpCd;
    private System.Windows.Forms.Label label5;
    private System.Windows.Forms.TextBox txtDecayCd;
    private System.Windows.Forms.Label label4;
    private System.Windows.Forms.TextBox txtVolLocGrp;
    private System.Windows.Forms.Label label3;
    private System.Windows.Forms.TextBox txtStateCd;
    private System.Windows.Forms.Label label2;
    private System.Windows.Forms.TextBox txtCullFld;
    private System.Windows.Forms.Label label1;
    private System.Windows.Forms.TextBox txtEcoSubCd;
    private System.Windows.Forms.Button btnTreeVolSingle;
    private System.Windows.Forms.Label label9;
    private System.Windows.Forms.TextBox txtActualHt;
    private System.Windows.Forms.Label label8;
    private System.Windows.Forms.TextBox txtHt;
    private System.Windows.Forms.Label label10;
    private System.Windows.Forms.TextBox txtCR;
    private System.Windows.Forms.Label label12;
    private System.Windows.Forms.TextBox txtTreeClCd;
    private System.Windows.Forms.Label label11;
    private System.Windows.Forms.TextBox txtStatusCd;
    private System.Windows.Forms.GroupBox groupBox3;
    private System.Windows.Forms.Label lblDryBioAg;
    private System.Windows.Forms.Label label20;
    private System.Windows.Forms.Label lbldryBioBole;
    private System.Windows.Forms.Label label19;
    private System.Windows.Forms.Label lblVOLCFNET;
    private System.Windows.Forms.Label label18;
    private System.Windows.Forms.Label lblVOLCSGRS;
    private System.Windows.Forms.Label label17;
    private System.Windows.Forms.Label lblVOLCFGRS;
        private Label lblVOLTSGRS;
        private System.Windows.Forms.Label label15;
    private System.Windows.Forms.Label label14;
    private System.Windows.Forms.TextBox txtRoughCull;
    private System.Windows.Forms.Label label13;
        private Label label22;
        private System.Windows.Forms.TextBox txtCull;
    private System.Windows.Forms.Button btnDefaultSingle;
    private System.Windows.Forms.Button btnLinkTableTest;
    private Button btnEdit;
    private Button btnLoad;
    private ComboBox cmbDatasource;
    private uc_gridview uc_gridview1 = new uc_gridview();
    private Button btnCancel;
    private Label lblPerc = new Label();
    private Queries m_oQueries = new Queries();
    string m_strTempDBFile = "";
        string m_strTreeSampleDBFile = "";
        string m_strSelectedDBFile = "";
        string m_strGridTableSource = "";
        string m_strSampleTvbcTable = Tables.Reference.DefaultTreeSampleTvbcTableName;
        string m_strTvbcTable = "tvbc_tree_data";
        private ProgressBarBasic.ProgressBarBasic progressBarBasic1;
    private Label label21;
        private FIA_Biosum_Manager.frmDialog m_frmTreeVolumeExport;

        private int m_intError = 0;
        private ComboBox cboDiaHtCd;
        private string m_strError;
        private Button btnExport;
        private ComboBox cboStandingDead;
        private Label label16;
        private SQLite.ADO.DataMgr m_oDataMgr = new SQLite.ADO.DataMgr();



        public frmFCSTreeVolumeEdit()
        {
            this.SetStyle(ControlStyles.OptimizedDoubleBuffer |
               ControlStyles.AllPaintingInWmPaint,
               true);

            InitializeComponent();
            groupBox1.Controls.Add(uc_gridview1);
            uc_gridview1.Top = 15; uc_gridview1.Left = 5;
            uc_gridview1.Width = groupBox1.Width - 10;
            uc_gridview1.Height = cmbDatasource.Top - uc_gridview1.Top - 5;
     
           
            uc_gridview1.CloseButton_Visible = false;
            uc_gridview1.Show();
            ResizeForm();
            m_strTempDBFile = frmMain.g_oUtils.getRandomFile(frmMain.g_oEnv.strTempDir, "db");
            m_strTreeSampleDBFile = $@"{frmMain.g_oEnv.strApplicationDataDirectory.Trim()}{ frmMain.g_strBiosumDataDir}{ Tables.Reference.DefaultTreeSampleDbFile}";
            bool bHasTvbcData = false;
            bool bHasFvsOut = false;
            if (File.Exists(m_strTreeSampleDBFile))
            {
                using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(m_oDataMgr.GetConnectionString(m_strTreeSampleDBFile)))
                {
                    conn.Open();
                    if (m_oDataMgr.TableExist(conn, m_strSampleTvbcTable))
                    {
                        bHasTvbcData = true;
                    }
                }
            }

            if (frmMain.g_oFrmMain.frmProject.uc_project1.m_strProjectDirectory.Trim().Length > 0)
            {
                // We have an open project
                m_oQueries.m_oFvs.LoadDatasource = true;
                m_oQueries.m_oFIAPlot.LoadDatasource = true;
                m_oQueries.LoadDatasources(true);

                // Check for summary table in FVS Out
                string strFvsOutDb = frmMain.g_oFrmMain.frmProject.uc_project1.m_strProjectDirectory.Trim() + Tables.FVS.DefaultFVSOutDbFile;
                if (File.Exists(strFvsOutDb))
                {
                    using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(m_oDataMgr.GetConnectionString(strFvsOutDb)))
                    {
                        conn.Open();
                        if (m_oDataMgr.TableExist(conn, Tables.FVS.DefaultFVSSummaryTableName))
                        {
                            bHasFvsOut = true;
                        }
                    }
                }

                //
                //OPEN CONNECTION TO FVSOUT_TREE_LIST DB FILE
                //
                string strFvsTreeListDb = $@"{frmMain.g_oFrmMain.frmProject.uc_project1.m_strProjectDirectory.Trim()}{Tables.FVS.DefaultFVSTreeListDbFile}";
                string strFVSTreeTableName = "";
                if (File.Exists(strFvsTreeListDb))
                {
                    using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(m_oDataMgr.GetConnectionString(strFvsTreeListDb)))
                    {
                        conn.Open();
                        if (m_oDataMgr.TableExist(conn, Tables.FVS.DefaultFVSCutTreeTvbcTableName))
                        {
                            strFVSTreeTableName = Tables.FVS.DefaultFVSCutTreeTvbcTableName;
                        }
                    }
                }

                cmbDatasource.Items.Clear();
                if (bHasFvsOut && !string.IsNullOrEmpty(strFVSTreeTableName))
                {
                    cmbDatasource.Items.Add(strFVSTreeTableName);
                }
            }
            else
            {
                cmbDatasource.Items.Clear();
            }
            if (bHasTvbcData)
            {
                cmbDatasource.Items.Add("Tree Sample TVBC");
            }
            LoadDefaultSingleRecordValues();
    }
     /// <summary>
    /// Required designer variable.
    /// </summary>
    private System.ComponentModel.IContainer components = null;

    /// <summary>
    /// Clean up any resources being used.
    /// </summary>
    /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
    protected override void Dispose( bool disposing )
    {
      if( disposing && ( components != null ) )
      {
        components.Dispose();
      }
      base.Dispose( disposing );
    }

    #region Windows Form Designer generated code

    /// <summary>
    /// Required method for Designer support - do not modify
    /// the contents of this method with the code editor.
    /// </summary>
    private void InitializeComponent()
    {
            this.btnTreeVolBatch = new System.Windows.Forms.Button();
            this.panel1 = new System.Windows.Forms.Panel();
            this.progressBarBasic1 = new ProgressBarBasic.ProgressBarBasic();
            this.btnCancel = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.cboStandingDead = new System.Windows.Forms.ComboBox();
            this.label16 = new System.Windows.Forms.Label();
            this.cboDiaHtCd = new System.Windows.Forms.ComboBox();
            this.label22 = new System.Windows.Forms.Label();
            this.btnDefaultSingle = new System.Windows.Forms.Button();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.lblVOLTSGRS = new System.Windows.Forms.Label();
            this.label21 = new System.Windows.Forms.Label();
            this.lblDryBioAg = new System.Windows.Forms.Label();
            this.lbldryBioBole = new System.Windows.Forms.Label();
            this.lblVOLCFNET = new System.Windows.Forms.Label();
            this.label20 = new System.Windows.Forms.Label();
            this.label18 = new System.Windows.Forms.Label();
            this.label19 = new System.Windows.Forms.Label();
            this.lblVOLCSGRS = new System.Windows.Forms.Label();
            this.label17 = new System.Windows.Forms.Label();
            this.lblVOLCFGRS = new System.Windows.Forms.Label();
            this.label15 = new System.Windows.Forms.Label();
            this.label14 = new System.Windows.Forms.Label();
            this.txtRoughCull = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.txtCullFld = new System.Windows.Forms.TextBox();
            this.txtDecayCd = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label13 = new System.Windows.Forms.Label();
            this.txtCull = new System.Windows.Forms.TextBox();
            this.label12 = new System.Windows.Forms.Label();
            this.txtTreeClCd = new System.Windows.Forms.TextBox();
            this.label11 = new System.Windows.Forms.Label();
            this.txtStatusCd = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.txtCR = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.txtActualHt = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.txtHt = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.txtDbh = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.txtSpCd = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.txtVolLocGrp = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.txtStateCd = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.txtEcoSubCd = new System.Windows.Forms.TextBox();
            this.btnTreeVolSingle = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.btnExport = new System.Windows.Forms.Button();
            this.btnEdit = new System.Windows.Forms.Button();
            this.btnLoad = new System.Windows.Forms.Button();
            this.cmbDatasource = new System.Windows.Forms.ComboBox();
            this.btnLinkTableTest = new System.Windows.Forms.Button();
            this.panel1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // btnTreeVolBatch
            // 
            this.btnTreeVolBatch.Location = new System.Drawing.Point(387, 293);
            this.btnTreeVolBatch.Name = "btnTreeVolBatch";
            this.btnTreeVolBatch.Size = new System.Drawing.Size(150, 21);
            this.btnTreeVolBatch.TabIndex = 2;
            this.btnTreeVolBatch.Text = "Batch Calculate Grid";
            this.btnTreeVolBatch.UseVisualStyleBackColor = true;
            this.btnTreeVolBatch.Click += new System.EventHandler(this.btnTreeVolBatch_Click);
            // 
            // panel1
            // 
            this.panel1.AutoScroll = true;
            this.panel1.Controls.Add(this.progressBarBasic1);
            this.panel1.Controls.Add(this.btnCancel);
            this.panel1.Controls.Add(this.groupBox2);
            this.panel1.Controls.Add(this.groupBox1);
            this.panel1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.panel1.Location = new System.Drawing.Point(0, 0);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(932, 578);
            this.panel1.TabIndex = 3;
            // 
            // progressBarBasic1
            // 
            this.progressBarBasic1.BackColor = System.Drawing.Color.White;
            this.progressBarBasic1.Font = new System.Drawing.Font("Arial", 10.25F);
            this.progressBarBasic1.ForeColor = System.Drawing.Color.ForestGreen;
            this.progressBarBasic1.Location = new System.Drawing.Point(12, 555);
            this.progressBarBasic1.Name = "progressBarBasic1";
            this.progressBarBasic1.Orientation = System.Windows.Forms.Orientation.Horizontal;
            this.progressBarBasic1.Size = new System.Drawing.Size(803, 23);
            this.progressBarBasic1.TabIndex = 33;
            this.progressBarBasic1.Text = "progressBarBasic1";
            this.progressBarBasic1.TextStyle = ProgressBarBasic.ProgressBarBasic.TextStyleType.Percentage;
            this.progressBarBasic1.Visible = false;
            // 
            // btnCancel
            // 
            this.btnCancel.Location = new System.Drawing.Point(820, 556);
            this.btnCancel.Name = "btnCancel";
            this.btnCancel.Size = new System.Drawing.Size(69, 23);
            this.btnCancel.TabIndex = 4;
            this.btnCancel.Text = "Cancel\r\n";
            this.btnCancel.UseVisualStyleBackColor = false;
            this.btnCancel.Visible = false;
            this.btnCancel.Click += new System.EventHandler(this.btnCancel_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.cboStandingDead);
            this.groupBox2.Controls.Add(this.label16);
            this.groupBox2.Controls.Add(this.cboDiaHtCd);
            this.groupBox2.Controls.Add(this.label22);
            this.groupBox2.Controls.Add(this.btnDefaultSingle);
            this.groupBox2.Controls.Add(this.groupBox3);
            this.groupBox2.Controls.Add(this.label14);
            this.groupBox2.Controls.Add(this.txtRoughCull);
            this.groupBox2.Controls.Add(this.label5);
            this.groupBox2.Controls.Add(this.txtCullFld);
            this.groupBox2.Controls.Add(this.txtDecayCd);
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Controls.Add(this.label13);
            this.groupBox2.Controls.Add(this.txtCull);
            this.groupBox2.Controls.Add(this.label12);
            this.groupBox2.Controls.Add(this.txtTreeClCd);
            this.groupBox2.Controls.Add(this.label11);
            this.groupBox2.Controls.Add(this.txtStatusCd);
            this.groupBox2.Controls.Add(this.label10);
            this.groupBox2.Controls.Add(this.txtCR);
            this.groupBox2.Controls.Add(this.label9);
            this.groupBox2.Controls.Add(this.txtActualHt);
            this.groupBox2.Controls.Add(this.label8);
            this.groupBox2.Controls.Add(this.txtHt);
            this.groupBox2.Controls.Add(this.label7);
            this.groupBox2.Controls.Add(this.txtDbh);
            this.groupBox2.Controls.Add(this.label6);
            this.groupBox2.Controls.Add(this.txtSpCd);
            this.groupBox2.Controls.Add(this.label4);
            this.groupBox2.Controls.Add(this.txtVolLocGrp);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.txtStateCd);
            this.groupBox2.Controls.Add(this.label1);
            this.groupBox2.Controls.Add(this.txtEcoSubCd);
            this.groupBox2.Controls.Add(this.btnTreeVolSingle);
            this.groupBox2.Location = new System.Drawing.Point(10, 330);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(877, 219);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "Tree Volumes And Biomass One Record Test";
            // 
            // cboStandingDead
            // 
            this.cboStandingDead.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboStandingDead.FormattingEnabled = true;
            this.cboStandingDead.Items.AddRange(new object[] {
            "1",
            "2",
            "3",
            "4",
            "5"});
            this.cboStandingDead.Location = new System.Drawing.Point(136, 103);
            this.cboStandingDead.Name = "cboStandingDead";
            this.cboStandingDead.Size = new System.Drawing.Size(50, 24);
            this.cboStandingDead.TabIndex = 37;
            // 
            // label16
            // 
            this.label16.AutoSize = true;
            this.label16.Location = new System.Drawing.Point(14, 107);
            this.label16.Name = "label16";
            this.label16.Size = new System.Drawing.Size(119, 17);
            this.label16.TabIndex = 36;
            this.label16.Text = "StandingDeadCd ";
            // 
            // cboDiaHtCd
            // 
            this.cboDiaHtCd.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboDiaHtCd.FormattingEnabled = true;
            this.cboDiaHtCd.Items.AddRange(new object[] {
            "1",
            "2"});
            this.cboDiaHtCd.Location = new System.Drawing.Point(433, 103);
            this.cboDiaHtCd.Name = "cboDiaHtCd";
            this.cboDiaHtCd.Size = new System.Drawing.Size(50, 24);
            this.cboDiaHtCd.TabIndex = 34;
            // 
            // label22
            // 
            this.label22.AutoSize = true;
            this.label22.Location = new System.Drawing.Point(373, 107);
            this.label22.Name = "label22";
            this.label22.Size = new System.Drawing.Size(60, 17);
            this.label22.TabIndex = 33;
            this.label22.Text = "DiaHtCd";
            // 
            // btnDefaultSingle
            // 
            this.btnDefaultSingle.Location = new System.Drawing.Point(18, 163);
            this.btnDefaultSingle.Name = "btnDefaultSingle";
            this.btnDefaultSingle.Size = new System.Drawing.Size(126, 40);
            this.btnDefaultSingle.TabIndex = 32;
            this.btnDefaultSingle.Text = "Default Values";
            this.btnDefaultSingle.UseVisualStyleBackColor = true;
            this.btnDefaultSingle.Click += new System.EventHandler(this.btnDefaultSingle_Click);
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.lblVOLTSGRS);
            this.groupBox3.Controls.Add(this.label21);
            this.groupBox3.Controls.Add(this.lblDryBioAg);
            this.groupBox3.Controls.Add(this.lbldryBioBole);
            this.groupBox3.Controls.Add(this.lblVOLCFNET);
            this.groupBox3.Controls.Add(this.label20);
            this.groupBox3.Controls.Add(this.label18);
            this.groupBox3.Controls.Add(this.label19);
            this.groupBox3.Controls.Add(this.lblVOLCSGRS);
            this.groupBox3.Controls.Add(this.label17);
            this.groupBox3.Controls.Add(this.lblVOLCFGRS);
            this.groupBox3.Controls.Add(this.label15);
            this.groupBox3.Location = new System.Drawing.Point(500, 15);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(303, 197);
            this.groupBox3.TabIndex = 31;
            this.groupBox3.TabStop = false;
            this.groupBox3.Text = "Results";
            // 
            // lblVOLTSGRS
            // 
            this.lblVOLTSGRS.BackColor = System.Drawing.Color.Beige;
            this.lblVOLTSGRS.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblVOLTSGRS.Location = new System.Drawing.Point(154, 93);
            this.lblVOLTSGRS.Name = "lblVOLTSGRS";
            this.lblVOLTSGRS.Size = new System.Drawing.Size(142, 30);
            this.lblVOLTSGRS.TabIndex = 22;
            this.lblVOLTSGRS.Text = "0";
            this.lblVOLTSGRS.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // label21
            // 
            this.label21.AutoSize = true;
            this.label21.Location = new System.Drawing.Point(185, 75);
            this.label21.Name = "label21";
            this.label21.Size = new System.Drawing.Size(84, 17);
            this.label21.TabIndex = 21;
            this.label21.Text = "VOLTSGRS";
            // 
            // lblDryBioAg
            // 
            this.lblDryBioAg.BackColor = System.Drawing.Color.Beige;
            this.lblDryBioAg.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblDryBioAg.Location = new System.Drawing.Point(154, 156);
            this.lblDryBioAg.Name = "lblDryBioAg";
            this.lblDryBioAg.Size = new System.Drawing.Size(142, 30);
            this.lblDryBioAg.TabIndex = 20;
            this.lblDryBioAg.Text = "0";
            this.lblDryBioAg.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // lbldryBioBole
            // 
            this.lbldryBioBole.BackColor = System.Drawing.Color.Beige;
            this.lbldryBioBole.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lbldryBioBole.Location = new System.Drawing.Point(4, 156);
            this.lbldryBioBole.Name = "lbldryBioBole";
            this.lbldryBioBole.Size = new System.Drawing.Size(142, 30);
            this.lbldryBioBole.TabIndex = 18;
            this.lbldryBioBole.Text = "0";
            this.lbldryBioBole.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // lblVOLCFNET
            // 
            this.lblVOLCFNET.BackColor = System.Drawing.Color.Beige;
            this.lblVOLCFNET.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblVOLCFNET.Location = new System.Drawing.Point(4, 93);
            this.lblVOLCFNET.Name = "lblVOLCFNET";
            this.lblVOLCFNET.Size = new System.Drawing.Size(142, 30);
            this.lblVOLCFNET.TabIndex = 16;
            this.lblVOLCFNET.Text = "0";
            this.lblVOLCFNET.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // label20
            // 
            this.label20.AutoSize = true;
            this.label20.Location = new System.Drawing.Point(185, 133);
            this.label20.Name = "label20";
            this.label20.Size = new System.Drawing.Size(88, 17);
            this.label20.TabIndex = 19;
            this.label20.Text = "DRYBIO_AG";
            // 
            // label18
            // 
            this.label18.AutoSize = true;
            this.label18.Location = new System.Drawing.Point(41, 75);
            this.label18.Name = "label18";
            this.label18.Size = new System.Drawing.Size(81, 17);
            this.label18.TabIndex = 15;
            this.label18.Text = "VOLCFNET";
            // 
            // label19
            // 
            this.label19.AutoSize = true;
            this.label19.Location = new System.Drawing.Point(33, 133);
            this.label19.Name = "label19";
            this.label19.Size = new System.Drawing.Size(105, 17);
            this.label19.TabIndex = 17;
            this.label19.Text = "DRYBIO_BOLE";
            // 
            // lblVOLCSGRS
            // 
            this.lblVOLCSGRS.BackColor = System.Drawing.Color.Beige;
            this.lblVOLCSGRS.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblVOLCSGRS.Location = new System.Drawing.Point(154, 39);
            this.lblVOLCSGRS.Name = "lblVOLCSGRS";
            this.lblVOLCSGRS.Size = new System.Drawing.Size(142, 30);
            this.lblVOLCSGRS.TabIndex = 12;
            this.lblVOLCSGRS.Text = "0";
            this.lblVOLCSGRS.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // label17
            // 
            this.label17.AutoSize = true;
            this.label17.Location = new System.Drawing.Point(185, 17);
            this.label17.Name = "label17";
            this.label17.Size = new System.Drawing.Size(84, 17);
            this.label17.TabIndex = 11;
            this.label17.Text = "VOLCSGRS";
            this.label17.Click += new System.EventHandler(this.label17_Click);
            // 
            // lblVOLCFGRS
            // 
            this.lblVOLCFGRS.BackColor = System.Drawing.Color.Beige;
            this.lblVOLCFGRS.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblVOLCFGRS.Location = new System.Drawing.Point(4, 39);
            this.lblVOLCFGRS.Name = "lblVOLCFGRS";
            this.lblVOLCFGRS.Size = new System.Drawing.Size(142, 30);
            this.lblVOLCFGRS.TabIndex = 10;
            this.lblVOLCFGRS.Text = "0";
            this.lblVOLCFGRS.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // label15
            // 
            this.label15.AutoSize = true;
            this.label15.Location = new System.Drawing.Point(41, 17);
            this.label15.Name = "label15";
            this.label15.Size = new System.Drawing.Size(83, 17);
            this.label15.TabIndex = 9;
            this.label15.Text = "VOLCFGRS";
            // 
            // label14
            // 
            this.label14.AutoSize = true;
            this.label14.Location = new System.Drawing.Point(367, 79);
            this.label14.Name = "label14";
            this.label14.Size = new System.Drawing.Size(73, 17);
            this.label14.TabIndex = 30;
            this.label14.Text = "RoughCull";
            // 
            // txtRoughCull
            // 
            this.txtRoughCull.Location = new System.Drawing.Point(431, 76);
            this.txtRoughCull.Name = "txtRoughCull";
            this.txtRoughCull.Size = new System.Drawing.Size(62, 22);
            this.txtRoughCull.TabIndex = 29;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(133, 79);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(65, 17);
            this.label5.TabIndex = 12;
            this.label5.Text = "DecayCd";
            // 
            // txtCullFld
            // 
            this.txtCullFld.Location = new System.Drawing.Point(59, 79);
            this.txtCullFld.Name = "txtCullFld";
            this.txtCullFld.Size = new System.Drawing.Size(65, 22);
            this.txtCullFld.TabIndex = 5;
            // 
            // txtDecayCd
            // 
            this.txtDecayCd.Location = new System.Drawing.Point(187, 79);
            this.txtDecayCd.Name = "txtDecayCd";
            this.txtDecayCd.Size = new System.Drawing.Size(62, 22);
            this.txtDecayCd.TabIndex = 11;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(15, 79);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(50, 17);
            this.label2.TabIndex = 6;
            this.label2.Text = "CullFld";
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Location = new System.Drawing.Point(255, 79);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(31, 17);
            this.label13.TabIndex = 28;
            this.label13.Text = "Cull";
            // 
            // txtCull
            // 
            this.txtCull.Location = new System.Drawing.Point(295, 79);
            this.txtCull.Name = "txtCull";
            this.txtCull.Size = new System.Drawing.Size(71, 22);
            this.txtCull.TabIndex = 27;
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Location = new System.Drawing.Point(372, 37);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(67, 17);
            this.label12.TabIndex = 26;
            this.label12.Text = "TreeClCd";
            // 
            // txtTreeClCd
            // 
            this.txtTreeClCd.Location = new System.Drawing.Point(434, 31);
            this.txtTreeClCd.Name = "txtTreeClCd";
            this.txtTreeClCd.Size = new System.Drawing.Size(59, 22);
            this.txtTreeClCd.TabIndex = 25;
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Location = new System.Drawing.Point(255, 37);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(65, 17);
            this.label11.TabIndex = 24;
            this.label11.Text = "StatusCd";
            // 
            // txtStatusCd
            // 
            this.txtStatusCd.Location = new System.Drawing.Point(308, 31);
            this.txtStatusCd.Name = "txtStatusCd";
            this.txtStatusCd.Size = new System.Drawing.Size(59, 22);
            this.txtStatusCd.TabIndex = 23;
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.Location = new System.Drawing.Point(15, 133);
            this.label10.Name = "label10";
            this.label10.Size = new System.Drawing.Size(117, 17);
            this.label10.TabIndex = 22;
            this.label10.Text = "Crown Ratio (CR)";
            // 
            // txtCR
            // 
            this.txtCR.Location = new System.Drawing.Point(137, 133);
            this.txtCR.Name = "txtCR";
            this.txtCR.Size = new System.Drawing.Size(70, 22);
            this.txtCR.TabIndex = 21;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Location = new System.Drawing.Point(374, 59);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(61, 17);
            this.label9.TabIndex = 20;
            this.label9.Text = "ActualHt";
            // 
            // txtActualHt
            // 
            this.txtActualHt.Location = new System.Drawing.Point(431, 53);
            this.txtActualHt.Name = "txtActualHt";
            this.txtActualHt.Size = new System.Drawing.Size(62, 22);
            this.txtActualHt.TabIndex = 19;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(255, 59);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(22, 17);
            this.label8.TabIndex = 18;
            this.label8.Text = "Ht";
            // 
            // txtHt
            // 
            this.txtHt.Location = new System.Drawing.Point(296, 55);
            this.txtHt.Name = "txtHt";
            this.txtHt.Size = new System.Drawing.Size(71, 22);
            this.txtHt.TabIndex = 17;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(131, 59);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(37, 17);
            this.label7.TabIndex = 16;
            this.label7.Text = "DBH";
            // 
            // txtDbh
            // 
            this.txtDbh.Location = new System.Drawing.Point(190, 55);
            this.txtDbh.Name = "txtDbh";
            this.txtDbh.Size = new System.Drawing.Size(59, 22);
            this.txtDbh.TabIndex = 15;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(15, 59);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(42, 17);
            this.label6.TabIndex = 14;
            this.label6.Text = "SpCd";
            // 
            // txtSpCd
            // 
            this.txtSpCd.Location = new System.Drawing.Point(66, 55);
            this.txtSpCd.Name = "txtSpCd";
            this.txtSpCd.Size = new System.Drawing.Size(59, 22);
            this.txtSpCd.TabIndex = 13;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(198, 107);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(91, 17);
            this.label4.TabIndex = 10;
            this.label4.Text = "Vol_Loc_Grp";
            // 
            // txtVolLocGrp
            // 
            this.txtVolLocGrp.Location = new System.Drawing.Point(282, 103);
            this.txtVolLocGrp.Name = "txtVolLocGrp";
            this.txtVolLocGrp.Size = new System.Drawing.Size(80, 22);
            this.txtVolLocGrp.TabIndex = 9;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(15, 37);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(58, 17);
            this.label3.TabIndex = 8;
            this.label3.Text = "StateCd";
            // 
            // txtStateCd
            // 
            this.txtStateCd.Location = new System.Drawing.Point(66, 34);
            this.txtStateCd.Name = "txtStateCd";
            this.txtStateCd.Size = new System.Drawing.Size(59, 22);
            this.txtStateCd.TabIndex = 7;
            this.txtStateCd.TextChanged += new System.EventHandler(this.txtStateCd_TextChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(131, 37);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(74, 17);
            this.label1.TabIndex = 4;
            this.label1.Text = "EcoSubCd";
            // 
            // txtEcoSubCd
            // 
            this.txtEcoSubCd.Location = new System.Drawing.Point(190, 34);
            this.txtEcoSubCd.Name = "txtEcoSubCd";
            this.txtEcoSubCd.Size = new System.Drawing.Size(59, 22);
            this.txtEcoSubCd.TabIndex = 3;
            // 
            // btnTreeVolSingle
            // 
            this.btnTreeVolSingle.Location = new System.Drawing.Point(193, 159);
            this.btnTreeVolSingle.Name = "btnTreeVolSingle";
            this.btnTreeVolSingle.Size = new System.Drawing.Size(98, 45);
            this.btnTreeVolSingle.TabIndex = 2;
            this.btnTreeVolSingle.Text = "Calculate Volume And Biomass";
            this.btnTreeVolSingle.UseVisualStyleBackColor = true;
            this.btnTreeVolSingle.Click += new System.EventHandler(this.btnTreeVolSingle_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.btnExport);
            this.groupBox1.Controls.Add(this.btnEdit);
            this.groupBox1.Controls.Add(this.btnLoad);
            this.groupBox1.Controls.Add(this.cmbDatasource);
            this.groupBox1.Controls.Add(this.btnLinkTableTest);
            this.groupBox1.Controls.Add(this.btnTreeVolBatch);
            this.groupBox1.Location = new System.Drawing.Point(3, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(886, 321);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Tree Volumes And Biomass Batch Test";
            // 
            // btnExport
            // 
            this.btnExport.Enabled = false;
            this.btnExport.Location = new System.Drawing.Point(553, 293);
            this.btnExport.Name = "btnExport";
            this.btnExport.Size = new System.Drawing.Size(150, 21);
            this.btnExport.TabIndex = 8;
            this.btnExport.Text = "Export Grid Values";
            this.btnExport.UseVisualStyleBackColor = true;
            this.btnExport.Click += new System.EventHandler(this.btnExport_Click);
            // 
            // btnEdit
            // 
            this.btnEdit.Location = new System.Drawing.Point(267, 293);
            this.btnEdit.Name = "btnEdit";
            this.btnEdit.Size = new System.Drawing.Size(114, 21);
            this.btnEdit.TabIndex = 7;
            this.btnEdit.Text = "Edit Selected Row";
            this.btnEdit.UseVisualStyleBackColor = true;
            this.btnEdit.Click += new System.EventHandler(this.btnEdit_Click);
            // 
            // btnLoad
            // 
            this.btnLoad.Location = new System.Drawing.Point(184, 292);
            this.btnLoad.Name = "btnLoad";
            this.btnLoad.Size = new System.Drawing.Size(77, 21);
            this.btnLoad.TabIndex = 6;
            this.btnLoad.Text = "Load";
            this.btnLoad.UseVisualStyleBackColor = true;
            this.btnLoad.Click += new System.EventHandler(this.btnLoad_Click);
            // 
            // cmbDatasource
            // 
            this.cmbDatasource.FormattingEnabled = true;
            this.cmbDatasource.Items.AddRange(new object[] {
            "Tree Sample TVBC"});
            this.cmbDatasource.Location = new System.Drawing.Point(12, 293);
            this.cmbDatasource.Name = "cmbDatasource";
            this.cmbDatasource.Size = new System.Drawing.Size(166, 24);
            this.cmbDatasource.TabIndex = 5;
            this.cmbDatasource.Text = "Tree Sample TVBC";
            // 
            // btnLinkTableTest
            // 
            this.btnLinkTableTest.Location = new System.Drawing.Point(719, 292);
            this.btnLinkTableTest.Name = "btnLinkTableTest";
            this.btnLinkTableTest.Size = new System.Drawing.Size(150, 21);
            this.btnLinkTableTest.TabIndex = 3;
            this.btnLinkTableTest.Text = "Test TVBC Workflow";
            this.btnLinkTableTest.UseVisualStyleBackColor = true;
            this.btnLinkTableTest.Click += new System.EventHandler(this.btnLinkTableTest_Click);
            // 
            // frmFCSTreeVolumeEdit
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(932, 578);
            this.Controls.Add(this.panel1);
            this.Name = "frmFCSTreeVolumeEdit";
            this.Text = "Tree Volume and Biomass Calculator Troubleshooter";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.frmFCSTreeVolumeEdit_FormClosing);
            this.Resize += new System.EventHandler(this.frmFCSTreeVolumeEdit_Resize);
            this.panel1.ResumeLayout(false);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.ResumeLayout(false);

    }

        #endregion

        public string GridTableSource
        {
            get { return this.m_strGridTableSource; }
        }
        public string GridDatabaseSource
        {
            get { return this.m_strSelectedDBFile; }
        }
        public DataTable GridDataTable
        {
            get {
                if (uc_gridview1 != null && uc_gridview1.m_ds != null)
                {
                    return uc_gridview1.m_ds.Tables[0];
                }
                else
                {
                    return null;
                }
            }
        }

        private void LoadDefaultSingleRecordValues()
    {
        this.txtActualHt.Text = "80";
        this.txtEcoSubCd.Text = "M313Al";
        this.txtCR.Text = "0";
        this.txtCull.Text = "0";
        this.txtDbh.Text = "20.0";
        this.txtHt.Text = "80";
        this.txtDecayCd.Text = "0";
        this.txtCullFld.Text = "0";
        this.txtRoughCull.Text = "0";
        this.txtStateCd.Text = "6";
        this.txtSpCd.Text = "202";
        this.txtStatusCd.Text = "1";
        this.txtTreeClCd.Text = "2";
        this.txtVolLocGrp.Text = "S26LCA";
        this.cboDiaHtCd.SelectedIndex = 0;
        selectedRow.Clear();

    }

    private void btnTreeVolSingle_Click( object sender, EventArgs e )
    {
        lblDryBioAg.Text = "0";
        lbldryBioBole.Text = "0";
        lblVOLCFGRS.Text = "0";
        lblVOLCFNET.Text = "0";
        lblVOLCSGRS.Text = "0";
        lblVOLTSGRS.Text = "0";

            string strColumns;
            string strValues;
            var columnsAndDataTypes = Tables.VolumeAndBiomass.ColumnsAndDataTypes;

            // Open the connection on the temp file and attach to the selected db file
            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(m_oDataMgr.GetConnectionString(m_strTempDBFile)))
            {
                conn.Open();
                // Attach selected database with tree records; @ToDo: Remember to detach at end
                m_oDataMgr.m_strSQL = $@"ATTACH DATABASE '{m_strSelectedDBFile}' AS TREES";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                // Attach TVBC database
                string strTvbcDb = $@"{frmMain.g_oEnv.strApplicationDataDirectory.Trim()}{frmMain.g_strBiosumDataDir}\{Tables.VolumeAndBiomass.DefaultTvbcWorkDatabase}";
                m_oDataMgr.m_strSQL = $@"ATTACH DATABASE '{strTvbcDb}' AS TVBC";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                bool bExists = m_oDataMgr.AttachedTableExist(conn, m_strTvbcTable);
                //delete and create work tables
                if (m_oDataMgr.AttachedTableExist(conn, $@"{m_strSampleTvbcTable}_calc"))
                    m_oDataMgr.SqlNonQuery(conn, $@"DROP TABLE {m_strSampleTvbcTable}_calc");

                m_oDataMgr.SqlQueryReader(conn, $"SELECT sql FROM TREES.sqlite_master WHERE type='table' AND name='{m_strSampleTvbcTable}'");
                if (m_oDataMgr.m_DataReader.HasRows)
                {
                    while (m_oDataMgr.m_DataReader.Read())
                    {
                        string strSql = Convert.ToString(m_oDataMgr.m_DataReader["sql"]);
                        string strCreateTableSql = strSql.Replace(m_strSampleTvbcTable, $@"TREES.{m_strSampleTvbcTable}_calc");
                        m_oDataMgr.SqlNonQuery(conn, strCreateTableSql);
                    }
                    m_oDataMgr.m_DataReader.Close();
                }

                //clean out tvbc input
                m_oDataMgr.SqlNonQuery(conn, $"DELETE FROM {m_strTvbcTable}");

                List<Tuple<string, string>> tvbcBiosumVolumesInputTableValues;

                if (selectedRow.Count > 0)
                    tvbcBiosumVolumesInputTableValues = new List<Tuple<string, string>>
                    {
                        Tuple.Create("TRE_CN", "1"),
                        Tuple.Create("FVS_TREE_ID", "1"),
                        Tuple.Create("BIOSUM_COND_ID", "1"),
                        Tuple.Create("STATECD", txtStateCd.Text.Trim()),
                        Tuple.Create("ECOSUBCD", $"'{txtEcoSubCd.Text.Trim()}'"),
                        Tuple.Create("STDORGCD", selectedRow[COL_STDORGCD]),
                        Tuple.Create("CONFIG_ID", $"'{txtVolLocGrp.Text.Trim()}'"),
                        Tuple.Create("BALIVE", selectedRow[COL_BALIVE]),
                        Tuple.Create("SPN", txtSpCd.Text),
                        Tuple.Create("STATUSCD", txtStatusCd.Text.Trim()),
                        Tuple.Create("STANDING_DEAD_CD", selectedRow[COL_STANDING_DEAD_CD]),
                        Tuple.Create("DIA", txtDbh.Text.Trim()),
                        Tuple.Create("HT", txtHt.Text.Trim()),
                        Tuple.Create("ACTUALHT", txtActualHt.Text.Trim()),
                        Tuple.Create("DIAHTCD", cboDiaHtCd.Text.Trim()),
                        Tuple.Create("CR", txtCR.Text.Trim()),
                        Tuple.Create("CULL", txtCull.Text.Trim()),
                        Tuple.Create("CULL_FLD",  txtCullFld.Text.Trim()),
                        Tuple.Create("ROUGHCULL", txtRoughCull.Text.Trim()),
                        Tuple.Create("CULLFORM", selectedRow[COL_CULLFORM]),
                        Tuple.Create("CULLMSTOP", selectedRow[COL_CULLMSTOP]),
                        Tuple.Create("DECAYCD", txtDecayCd.Text.Trim()),
                        Tuple.Create("UPPER_DIA", selectedRow[COL_UPPER_DIA]),
                        Tuple.Create("UPPER_DIA_HT", selectedRow[COL_UPPER_DIA_HT]),
                        Tuple.Create("CENTROID_DIA", selectedRow[COL_CENTROID_DIA]),
                        Tuple.Create("CENTROID_DIA_HT_ACTUAL", selectedRow[COL_CENTROID_DIA_HT_ACTUAL]),
                        Tuple.Create("HTDMP", selectedRow[COL_HTDMP]),
                        Tuple.Create("WDLDSTEM", selectedRow[COL_WDLDSTEM]),
                        Tuple.Create("TREECLCD", txtTreeClCd.Text.Trim()),
                        Tuple.Create("SITREE", "NULL")
                    };
                else tvbcBiosumVolumesInputTableValues = new List<Tuple<string, string>>
                {
                        Tuple.Create("TRE_CN", "1"),
                        Tuple.Create("FVS_TREE_ID", "1"),
                        Tuple.Create("BIOSUM_COND_ID", "1"),
                        Tuple.Create("STATECD", txtStateCd.Text.Trim()),
                        Tuple.Create("ECOSUBCD", $"'{txtEcoSubCd.Text.Trim()}'"),
                        Tuple.Create("STDORGCD", "0"),
                        Tuple.Create("CONFIG_ID", $"'{txtVolLocGrp.Text.Trim()}'"),
                        Tuple.Create("BALIVE", "110"),
                        Tuple.Create("SPN", txtSpCd.Text),
                        Tuple.Create("STATUSCD", txtStatusCd.Text.Trim()),
                        Tuple.Create("STANDING_DEAD_CD", "NULL"),
                        Tuple.Create("DIA", txtDbh.Text.Trim()),
                        Tuple.Create("HT", txtHt.Text.Trim()),
                        Tuple.Create("ACTUALHT", txtActualHt.Text.Trim()),
                        Tuple.Create("DIAHTCD", cboDiaHtCd.Text.Trim()),
                        Tuple.Create("CR", txtCR.Text.Trim()),
                        Tuple.Create("CULL", txtCull.Text.Trim()),
                        Tuple.Create("CULL_FLD", txtCullFld.Text.Trim()),
                        Tuple.Create("ROUGHCULL", txtRoughCull.Text.Trim()),
                        Tuple.Create("CULLFORM", "NULL"),
                        Tuple.Create("CULLMSTOP", "NULL"),
                        Tuple.Create("DECAYCD", txtDecayCd.Text.Trim()),
                        Tuple.Create("UPPER_DIA", "NULL"),
                        Tuple.Create("UPPER_DIA_HT", "NULL"),
                        Tuple.Create("CENTROID_DIA", "NULL"),
                        Tuple.Create("CENTROID_DIA_HT_ACTUAL", "NULL"),
                        Tuple.Create("HTDMP", "NULL"),
                        Tuple.Create("WDLDSTEM", "NULL"),
                        Tuple.Create("TREECLCD", txtTreeClCd.Text.Trim()),
                        Tuple.Create("SITREE", "NULL")
                };
                strColumns = string.Join(",", tvbcBiosumVolumesInputTableValues.Select(pair => pair.Item1));
                strValues = string.Join(",", tvbcBiosumVolumesInputTableValues.Select(pair => pair.Item2));


                m_oDataMgr.m_strSQL = $"INSERT INTO {m_strTvbcTable} ({strColumns}) VALUES ({strValues})";
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile,
                        m_oDataMgr.m_strSQL + "\r\n\r\n");
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
            }

            frmMain.g_oDelegate.SetStatusBarPanelTextValue(frmMain.g_sbpInfo.Parent, 1,
                "Checking required files for volume and biomass calculations...Stand By");

            //RUN JAVA APP TO CALCULATE VOLUME/BIOMASS
            m_intError = 0; //re-initialize error value
            if (System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\" + Tables.VolumeAndBiomass.DefaultTvbcWorkDatabase) == false)
            {
                m_intError = -1;
                m_strError = frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\" + Tables.VolumeAndBiomass.DefaultTvbcWorkDatabase + " not found";
            }

            if (m_intError == 0 && System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\FIA_TreeVBC.jar") == false)
            {
                m_intError = -1;
                m_strError = frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\FIA_TreeVBC.jar not found";
            }

            if (m_intError == 0 && System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_tree_calc.bat") == false)
            {
                m_intError = -1;
                m_strError = frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_tree_calc.bat not found";
            }

            if (m_intError == 0)
            {
                //tvbc_tree_calc.bat takes two arguments; #1 show window when running; #2 (optional) show msgbox when done
                frmMain.g_oUtils.RunProcess(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum", "tvbc_tree_calc.bat N", "BAT", false);
                // Note: the name of the error log is also in the tvbc_tree_calc.bat file
                if (System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_error_msg.txt"))
                {
                    // When standard out is redirected to this file, the .bat file creates a zero length file
                    m_strError = System.IO.File.ReadAllText(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_error_msg.txt");
                    if (!string.IsNullOrEmpty(m_strError))
                    {
                        if (m_strError.IndexOf("JAVA.EXE", 0) > 0)
                            m_strError = "Problem detected running JAVA.EXE. Check log at " + frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_error_msg.txt";
                        m_intError = -2;
                    }
                }
            }

            //Get returned results from SQLite
            frmMain.g_oDelegate.SetStatusBarPanelTextValue(frmMain.g_sbpInfo.Parent, 1,
                "Gathering results from tvbc_tree_data.db...Stand By");

            //Parse SQLite output and insert into Biosum_Calc_Output table
            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(m_oDataMgr.GetConnectionString($@"{frmMain.g_oEnv.strApplicationDataDirectory.Trim()}{frmMain.g_strBiosumDataDir}\{Tables.VolumeAndBiomass.DefaultTvbcWorkDatabase}")))
            {
                conn.Open();
                //Update results for single value
                if (m_intError == 0)
                {
                    m_oDataMgr.SqlQueryReader(conn, $"SELECT * FROM {Tables.VolumeAndBiomass.TvbcTreeDataCalcTable}");
                    if (m_oDataMgr.m_DataReader.HasRows)
                    {
                        while (m_oDataMgr.m_DataReader.Read())
                        {
                            lblDryBioAg.Text = m_oDataMgr.m_DataReader["DRYBIO_AG"] != DBNull.Value
                                ? m_oDataMgr.m_DataReader["DRYBIO_AG"].ToString()
                                : "NULL";
                            lbldryBioBole.Text = m_oDataMgr.m_DataReader["DRYBIO_BOLE"] != DBNull.Value
                                ? m_oDataMgr.m_DataReader["DRYBIO_BOLE"].ToString()
                                : "NULL";
                            lblVOLCFGRS.Text = m_oDataMgr.m_DataReader["VOLCFGRS"] != DBNull.Value
                                ? m_oDataMgr.m_DataReader["VOLCFGRS"].ToString()
                                : "NULL";
                            lblVOLCFNET.Text = m_oDataMgr.m_DataReader["VOLCFNET"] != DBNull.Value
                                ? m_oDataMgr.m_DataReader["VOLCFNET"].ToString()
                                : "NULL";
                            lblVOLCSGRS.Text = m_oDataMgr.m_DataReader["VOLCSGRS"] != DBNull.Value
                                ? m_oDataMgr.m_DataReader["VOLCSGRS"].ToString()
                                : "NULL";
                            lblVOLTSGRS.Text = m_oDataMgr.m_DataReader["VOLTSGRS"] != DBNull.Value
                                ? m_oDataMgr.m_DataReader["VOLTSGRS"].ToString()
                                : "NULL";                        }
                    }

                    m_oDataMgr.m_DataReader.Close();
                    m_oDataMgr.m_DataReader.Dispose();
                }
                else
                {
                    lblDryBioAg.Text = "ERROR";
                    lbldryBioBole.Text = "ERROR";
                    lblVOLCFGRS.Text = "ERROR";
                    lblVOLCSGRS.Text = "ERROR";
                    lblVOLCFNET.Text = "ERROR";
                    lblVOLTSGRS.Text = "ERROR";
                    MessageBox.Show(m_strError, "FIA Biosum", MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Error);
                }
            }
            RunBatch_Finished();
    }

    private void btnDefaultSingle_Click(object sender, EventArgs e)
    {
        LoadDefaultSingleRecordValues();
    }
    private void btnTreeVolBatch_Click(object sender, EventArgs e)
    {
            if (m_strGridTableSource.Trim().Length == 0) return;
            RunBatchTvbc_Start();
    }
        private void RunBatchTvbc_Start()
        {
            btnCancel.Visible = true;
            btnCancel.Invalidate();
            btnCancel.Refresh();
            groupBox1.Enabled = false;
            groupBox2.Enabled = false;
            groupBox3.Enabled = false;
            btnExport.Enabled = false;
            frmMain.g_oDelegate.InitializeThreadEvents();
            frmMain.g_oDelegate.m_oEventStopThread.Reset();
            frmMain.g_oDelegate.m_oEventThreadStopped.Reset();
            frmMain.g_oDelegate.m_oThread = new Thread(new ThreadStart(this.RunBatchTvbc_Main));
            frmMain.g_oDelegate.m_oThread.IsBackground = true;
            frmMain.g_oDelegate.m_oThread.Start();
        }
       private void btnExport_Click(object sender, EventArgs e)
        {
            this.m_frmTreeVolumeExport = new frmDialog();
            this.m_frmTreeVolumeExport.MaximizeBox = true;
            this.m_frmTreeVolumeExport.MinimizeBox = false;
            this.m_frmTreeVolumeExport.BackColor = System.Drawing.SystemColors.Control;
            this.m_frmTreeVolumeExport.Text = "Export Tree Volume and Biomass Results";
            this.m_frmTreeVolumeExport.Initialize_Tree_Volume_Export_User_Control(this);
            this.m_frmTreeVolumeExport.Show();
        }

 

        private void RunBatchTvbc_Main()
        {
            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
            {
                frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, "\r\n//\r\n");
                frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile,
                    "//frmFCSTreeVolumeEdit.RunBatchTvbc_Main \r\n");
                frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, "//\r\n");
            }

            string strTable = m_strGridTableSource.Trim();
            var columnsAndDataTypes = Tables.VolumeAndBiomass.ColumnsAndDataTypes;
            string strColumns = "";
            string strValues = "";
            int intRecordCount = 0;
            int intThermValue = 0;
            // Reset error indicator to 0
            m_intError = 0;
            

            System.Data.DataRow p_rowFound;

            frmMain.g_oDelegate.CurrentThreadProcessName = "RunBatch_Main";
            frmMain.g_oDelegate.CurrentThreadProcessStarted = true;
            frmMain.g_oDelegate.SetControlPropertyValue(progressBarBasic1, "Minimum", 0);
            frmMain.g_oDelegate.SetControlPropertyValue(progressBarBasic1, "Value", 0);
            frmMain.g_oDelegate.SetControlPropertyValue(progressBarBasic1, "Maximum", 100);
            frmMain.g_oDelegate.SetControlPropertyValue(progressBarBasic1, "Visible", true);

            // Open the connection on the temp file and attach to the selected db file
            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(m_oDataMgr.GetConnectionString(m_strTempDBFile)))
            {
                conn.Open();
                // Attach selected database with tree records; @ToDo: Remember to detach at end
                m_oDataMgr.m_strSQL = $@"ATTACH DATABASE '{m_strSelectedDBFile}' AS TREES";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                intRecordCount = Convert.ToInt32(m_oDataMgr.getRecordCount(conn, "SELECT COUNT(*) FROM " + strTable, strTable));
                // Attach TVBC database
                string strTvbcDb = $@"{frmMain.g_oEnv.strApplicationDataDirectory.Trim()}{frmMain.g_strBiosumDataDir}\{Tables.VolumeAndBiomass.DefaultTvbcWorkDatabase}";
                m_oDataMgr.m_strSQL = $@"ATTACH DATABASE '{strTvbcDb}' AS TVBC";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                bool bExists = m_oDataMgr.AttachedTableExist(conn, m_strTvbcTable);

                frmMain.g_oDelegate.SetStatusBarPanelTextValue(frmMain.g_sbpInfo.Parent, 1,
                    "Building inputs for BioSumComps Volume and Biomass calculations...Stand By");
                intThermValue++;
                UpdateThermPercent(0, intRecordCount * 3 + 8, intThermValue);


                    //delete and create work tables
                    if (m_oDataMgr.AttachedTableExist(conn, $@"{m_strSampleTvbcTable}_calc"))
                        m_oDataMgr.SqlNonQuery(conn, $@"DROP TABLE {m_strSampleTvbcTable}_calc");
                    if (strTable.Equals(m_strSampleTvbcTable))
                    {
                        m_oDataMgr.SqlQueryReader(conn, $"SELECT sql FROM TREES.sqlite_master WHERE type='table' AND name='{m_strSampleTvbcTable}'");
                        if (m_oDataMgr.m_DataReader.HasRows)
                        {
                            while (m_oDataMgr.m_DataReader.Read())
                            {
                                string strSql = Convert.ToString(m_oDataMgr.m_DataReader["sql"]);
                                string strCreateTableSql = strSql.Replace(m_strSampleTvbcTable, $@"TREES.{m_strSampleTvbcTable}_calc");
                                m_oDataMgr.SqlNonQuery(conn, strCreateTableSql);
                            }
                            m_oDataMgr.m_DataReader.Close();
                        }
                    }

                    //clean out tvbc input
                    m_oDataMgr.SqlNonQuery(conn, $"DELETE FROM {m_strTvbcTable}");

                    intThermValue++;
                    UpdateThermPercent(0, intRecordCount * 3 + 8, intThermValue);

                    //step 6 - insert records
                    frmMain.g_oDelegate.SetStatusBarPanelTextValue(frmMain.g_sbpInfo.Parent, 1,
                        "Prepare Tree Data For BioSumComps Volume and Biomass calculations...Stand By");
                if (strTable != Tables.VolumeAndBiomass.BiosumVolumesInputTable)
                {

                    var treeToTvbcBiosumVolumesInputTable = new List<Tuple<string, string>>
                {
                    Tuple.Create("TRE_CN", "CAST(ID AS TEXT)"),
                    Tuple.Create("FVS_TREE_ID", "TRIM(FVS_TREE_id)"),
                    Tuple.Create("BIOSUM_COND_ID", "BIOSUM_COND_ID"),
                    Tuple.Create("STATECD", "CAST(SUBSTR(BIOSUM_COND_ID,6,2) AS INTEGER) AS STATECD"),
                    Tuple.Create("ECOSUBCD", "TRIM(ECOSUBCD)"),
                    Tuple.Create("STDORGCD", "STDORGCD"),
                    Tuple.Create("CONFIG_ID", "TRIM(VOL_LOC_GRP)"),
                    Tuple.Create("BALIVE", "BALIVE"),
                    Tuple.Create("SPN","SPCD"),
                    Tuple.Create("STATUSCD", "STATUSCD"),
                    Tuple.Create("STANDING_DEAD_CD", "STANDING_DEAD_CD"),
                    Tuple.Create("DIA", "DIA"),
                    Tuple.Create("HT", "HT"),
                    Tuple.Create("ACTUALHT", "ACTUALHT"),
                    Tuple.Create("DIAHTCD", "DIAHTCD"),
                    Tuple.Create("CR", "CR"),
                    Tuple.Create("CULL", "CULL"),
                    Tuple.Create("CULL_FLD", "CULL_FLD"),
                    Tuple.Create("ROUGHCULL", "ROUGHCULL"),
                    Tuple.Create("CULLFORM", "CULLFORM"),
                    Tuple.Create("CULLMSTOP", "CULLMSTOP"),
                    Tuple.Create("DECAYCD", "DECAYCD"),
                    Tuple.Create("UPPER_DIA", "UPPER_DIA"),
                    Tuple.Create("UPPER_DIA_HT", "UPPER_DIA_HT"),
                    Tuple.Create("CENTROID_DIA", "CENTROID_DIA"),
                    Tuple.Create("CENTROID_DIA_HT_ACTUAL", "CENTROID_DIA_HT_ACTUAL"),
                    Tuple.Create("HTDMP", "HTDMP"),
                    Tuple.Create("WDLDSTEM", "WDLDSTEM"),
                    Tuple.Create("TREECLCD", "TREECLCD"),
                    Tuple.Create("SITREE", "SITREE")
                };
                    strColumns = string.Join(",", treeToTvbcBiosumVolumesInputTable.Select(e => e.Item1));
                    strValues = string.Join(",", treeToTvbcBiosumVolumesInputTable.Select(e => e.Item2));

                    // Writing from treeSample to tvbc_tree_data
                    m_oDataMgr.m_strSQL = $"INSERT INTO {m_strTvbcTable} ({strColumns}) SELECT {strValues} FROM {strTable} WHERE DIA >= 1.0";
                    if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                        frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile,
                            m_oDataMgr.m_strSQL + "\r\n\r\n");
                    m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                }
                else
                {
                    // This is a separate path because dbh vs dia
                    var treeToTvbcBiosumVolumesInputTable = new List<Tuple<string, string>>
                {
                    Tuple.Create("TRE_CN", "CAST(ID AS TEXT)"),
                    Tuple.Create("FVS_TREE_ID", "TRIM(FVS_TREE_id)"),
                    Tuple.Create("BIOSUM_COND_ID", "BIOSUM_COND_ID"),
                    Tuple.Create("STATECD", "CAST(SUBSTR(BIOSUM_COND_ID,6,2) AS INTEGER) AS STATECD"),
                    Tuple.Create("ECOSUBCD", "TRIM(ECOSUBCD)"),
                    Tuple.Create("STDORGCD", "STDORGCD"),
                    Tuple.Create("CONFIG_ID", "TRIM(VOL_LOC_GRP)"),
                    Tuple.Create("BALIVE", "BALIVE"),
                    Tuple.Create("SPN","SPCD"),
                    Tuple.Create("STATUSCD", "STATUSCD"),
                    Tuple.Create("STANDING_DEAD_CD", "STANDING_DEAD_CD"),
                    Tuple.Create("DIA", "DBH"),
                    Tuple.Create("HT", "HT"),
                    Tuple.Create("ACTUALHT", "ACTUALHT"),
                    Tuple.Create("DIAHTCD", "DIAHTCD"),
                    Tuple.Create("CR", "CR"),
                    Tuple.Create("CULL", "CULL"),
                    Tuple.Create("CULL_FLD", "CULL_FLD"),
                    Tuple.Create("ROUGHCULL", "ROUGHCULL"),
                    Tuple.Create("CULLFORM", "CULLFORM"),
                    Tuple.Create("CULLMSTOP", "CULLMSTOP"),
                    Tuple.Create("DECAYCD", "DECAYCD"),
                    Tuple.Create("UPPER_DIA", "UPPER_DIA"),
                    Tuple.Create("UPPER_DIA_HT", "UPPER_DIA_HT"),
                    Tuple.Create("CENTROID_DIA", "CENTROID_DIA"),
                    Tuple.Create("CENTROID_DIA_HT_ACTUAL", "CENTROID_DIA_HT_ACTUAL"),
                    Tuple.Create("HTDMP", "HTDMP"),
                    Tuple.Create("WDLDSTEM", "WDLDSTEM"),
                    Tuple.Create("TREECLCD", "TREECLCD"),
                    Tuple.Create("SITREE", "SITREE")
                };
                    strColumns = string.Join(",", treeToTvbcBiosumVolumesInputTable.Select(e => e.Item1));
                    strValues = string.Join(",", treeToTvbcBiosumVolumesInputTable.Select(e => e.Item2));

                    // Writing from treeSample to tvbc_tree_data
                    m_oDataMgr.m_strSQL = $"INSERT INTO {m_strTvbcTable} ({strColumns}) SELECT {strValues} FROM {strTable} WHERE DBH >= 1.0";
                    if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                        frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile,
                            m_oDataMgr.m_strSQL + "\r\n\r\n");
                    m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                }

                intThermValue++;
                UpdateThermPercent(0, intRecordCount * 3 + 8, intThermValue);


                m_oDataMgr.m_DataReader.Close();
                m_oDataMgr.m_DataReader.Dispose();
                m_oDataMgr.m_strSQL = $@"DETACH DATABASE 'TREES'";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                m_oDataMgr.m_strSQL = $@"DETACH DATABASE 'TVBC'";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
            }

            //RUN JAVA APP TO CALCULATE VOLUME/BIOMASS
            if (System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\" + Tables.VolumeAndBiomass.DefaultTvbcWorkDatabase) == false)
            {
                m_intError = -1;
                m_strError = frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\" + Tables.VolumeAndBiomass.DefaultTvbcWorkDatabase + " not found";
            }

            if (m_intError == 0 && System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\FIA_TreeVBC.jar") == false)
            {
                m_intError = -1;
                m_strError = frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\FIA_TreeVBC.jar not found";
            }

            if (m_intError == 0 && System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_tree_calc.bat") == false)
            {
                m_intError = -1;
                m_strError = frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_tree_calc.bat not found";
            }

            if (m_intError == 0)
            {
                frmMain.g_oUtils.RunProcess(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum", "tvbc_tree_calc.bat N", "BAT", false);
                // Note: the name of the error log is also in the tvbc_tree_calc.bat file
                if (System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_error_msg.txt"))
                {
                    // When standard out is redirected to this file, the .bat file creates a zero length file
                    m_strError = System.IO.File.ReadAllText(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_error_msg.txt");
                    if (!string.IsNullOrEmpty(m_strError))
                    {
                        if (m_strError.IndexOf("JAVA.EXE", 0) > 0)
                            m_strError = "Problem detected running JAVA.EXE. Check log at " + frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_error_msg.txt";
                        m_intError = -2;
                    }
                }
            }

            intThermValue++;
            UpdateThermPercent(0, intRecordCount * 3 + 8, intThermValue);

            //step 7 - Get returned results from SQLite
            frmMain.g_oDelegate.SetStatusBarPanelTextValue(frmMain.g_sbpInfo.Parent, 1,
                "Wait For FIA_TreeVBC.jar Volume and Biomass Calculations To Complete...Stand By");

            //Parse SQLite output and insert into Biosum_Calc_Output table
            using (System.Data.SQLite.SQLiteConnection conn =
                    new System.Data.SQLite.SQLiteConnection(m_oDataMgr.GetConnectionString(m_strTempDBFile)))
            {
                conn.Open();

                // Attach TVBC database
                string strTvbcDb = $@"{frmMain.g_oEnv.strApplicationDataDirectory.Trim()}{frmMain.g_strBiosumDataDir}\{Tables.VolumeAndBiomass.DefaultTvbcWorkDatabase}";
                m_oDataMgr.m_strSQL = $@"ATTACH DATABASE '{strTvbcDb}' AS TVBC";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                UpdateThermPercent(0, intRecordCount * 3 + 8, intThermValue);

                //Update grid with returned results
                frmMain.g_oDelegate.SetStatusBarPanelTextValue(frmMain.g_sbpInfo.Parent, 1,
                    "Update Grid With Volume Values...Stand By");
                if (m_intError == 0)
                {
                    m_oDataMgr.SqlQueryReader(conn, $"SELECT * FROM tvbc_tree_data_calc");
                    if (m_oDataMgr.m_DataReader.HasRows)
                    {
                        DataColumn[] colPk = new DataColumn[1];
                        colPk[0] = uc_gridview1.m_ds.Tables[0].Columns["id"];
                        uc_gridview1.m_ds.Tables[0].PrimaryKey = colPk;
                        while (m_oDataMgr.m_DataReader.Read())
                        {
                            if (intThermValue < intRecordCount * 3 + 8)
                            {
                                intThermValue++;
                                UpdateThermPercent(0, intRecordCount * 3 + 8, intThermValue);
                            }

                            System.Object[] p_searchID = new Object[1];
                            p_searchID[0] = Convert.ToInt32(m_oDataMgr.m_DataReader["tre_cn"]);
                            p_rowFound = uc_gridview1.m_ds.Tables[0].Rows.Find(p_searchID[0]);
                            
                            if (p_rowFound != null)
                            {
                                for (int i = 0; i < Tables.VolumeAndBiomass.TvbcVolAndBio.Length; i++)
                                {
                                    string nextColName = Tables.VolumeAndBiomass.TvbcVolAndBio[i];
                                    if (m_oDataMgr.m_DataReader[nextColName] != DBNull.Value)
                                        p_rowFound[nextColName] = 
                                            Convert.ToDouble(m_oDataMgr.m_DataReader[nextColName]);
                                    else p_rowFound[nextColName] = DBNull.Value;
                                }
                            }
                        }
                        m_oDataMgr.m_DataReader.Close();
                        m_oDataMgr.m_DataReader.Dispose();
                    }
                    UpdateThermPercent(0, intRecordCount * 3 + 8, intRecordCount * 3 + 8);
                    if (m_intError == 0 && strTable.Equals(m_strSampleTvbcTable))
                    {
                        // Attach TreeSample database
                        m_oDataMgr.m_strSQL = $@"ATTACH DATABASE '{m_strSelectedDBFile}' AS TREES";
                        m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                        // Copy all records to calc table
                        m_oDataMgr.m_strSQL = $@"INSERT INTO TREES.{m_strSampleTvbcTable}_calc SELECT * FROM {m_strSampleTvbcTable}";
                        m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                        // Update the volumes and biomasses
                        StringBuilder sb = new StringBuilder();
                        sb.Append($@"UPDATE {m_strSampleTvbcTable}_calc SET ");
                        string strUpdate = "";
                        for (int i = 0; i < Tables.VolumeAndBiomass.TvbcVolAndBio.Length; i++)
                        {
                            strUpdate = strUpdate + $@"{Tables.VolumeAndBiomass.TvbcVolAndBio[i]} = t.{Tables.VolumeAndBiomass.TvbcVolAndBio[i]},";
                        }
                        sb.Append(strUpdate.TrimEnd(','));
                        sb.Append($@" FROM tvbc_tree_data_calc t WHERE CAST(TRIM(t.tre_cn) as INTEGER) = {m_strSampleTvbcTable}_calc.id;");
                        m_oDataMgr.m_strSQL = sb.ToString();
                        m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                    }
                }
                else
                {
                    MessageBox.Show(m_strError, "FIA Biosum", MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Error);
                }
            }

            frmMain.g_oDelegate.SetControlPropertyValue(progressBarBasic1, "Visible", false);
            frmMain.g_oDelegate.SetControlPropertyValue(btnCancel, "Visible", false);
            RunBatch_Finished();

            frmMain.g_oDelegate.CurrentThreadProcessDone = true;
            frmMain.g_oDelegate.m_oEventThreadStopped.Set();
            this.Invoke(frmMain.g_oDelegate.m_oDelegateThreadFinished);
            if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
                frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, "---Leaving: frmFCSTreeVolumeEdit.RunBatch_Main \r\n");
        }
        private void RunBatch_Finished()
    {
        frmMain.g_oDelegate.SetControlPropertyValue(progressBarBasic1, "Visible", false);
        frmMain.g_oDelegate.SetControlPropertyValue(btnCancel, "Visible", false);
        frmMain.g_oDelegate.SetControlPropertyValue(groupBox1, "Enabled", true);
        frmMain.g_oDelegate.SetControlPropertyValue(groupBox2, "Enabled", true);
        frmMain.g_oDelegate.SetControlPropertyValue(groupBox3, "Enabled", true);
            frmMain.g_oDelegate.SetControlPropertyValue(btnExport, "Enabled", true);
            frmMain.g_oDelegate.SetStatusBarPanelTextValue(frmMain.g_sbpInfo.Parent, 1, "Ready");
    }
    private void UpdateThermPercent(int p_intMin, int p_intMax, int p_intValue)
    {
        int intPercent = (int)(((double)(p_intValue - p_intMin) /
            (double)(p_intMax - p_intMin)) * 100);

        frmMain.g_oDelegate.SetControlPropertyValue(progressBarBasic1, "Value", intPercent);

    }
    private void button1_Click(object sender, EventArgs e)
    {
    }
       

    private void btnLoad_Click(object sender, EventArgs e)
    {
            if (cmbDatasource.Text.Trim().ToUpper() == "TREE SAMPLE TVBC") LoadTreeSampleTvbc();
            else
            {
                string strFvsOutDb = $@"{frmMain.g_oFrmMain.frmProject.uc_project1.m_strProjectDirectory.Trim()}{Tables.FVS.DefaultFVSTreeListDbFile}";
                using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(m_oDataMgr.GetConnectionString(strFvsOutDb)))
                {
                    conn.Open();
                    m_oDataMgr.m_strSQL = "SELECT count(fvs_variant) FROM " + Tables.FVS.DefaultFVSCutTreeTvbcTableName + "  LIMIT 1";
                    if (m_oDataMgr.getRecordCount(conn, m_oDataMgr.m_strSQL, "fvs_variant") > 0)

                    {
                        FIA_Biosum_Manager.frmDialog oDlg = new frmDialog();
                        oDlg.uc_select_list_item1.lblTitle.Text = "FVS Variant";
                        oDlg.uc_select_list_item1.listBox1.Sorted = true;
                        oDlg.uc_select_list_item1.lblMsg.Hide();
                        oDlg.uc_select_list_item1.loadvalues(m_oDataMgr, conn,
                                                        "SELECT DISTINCT fvs_variant, rxPackage FROM " + Tables.FVS.DefaultFVSCutTreeTvbcTableName, new string[] { "fvs_variant", "rxPackage" });
                        oDlg.uc_select_list_item1.Show();

                        DialogResult result = oDlg.ShowDialog();
                        if (result == DialogResult.OK)
                        {
                            if (oDlg.uc_select_list_item1.listBox1.SelectedItems.Count > 0)
                            {
                                string strSelected = oDlg.uc_select_list_item1.listBox1.SelectedItems[0].ToString().Trim();
                                if (!string.IsNullOrEmpty(strSelected))
                                {
                                    string[] arrPieces = strSelected.Split('|');
                                    if (arrPieces.Length == 2)
                                    {
                                        LoadFVSOutTrees(arrPieces[0].Trim(), arrPieces[1].Trim());
                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("No items selected!", "FIA BioSum");
                            }
                        }
                        oDlg.Dispose();
                    }
                }

            }
    }
    private void LoadFVSOutTrees(string strFvsVariant, string strRxPackage)
    {
        if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
        {
            frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, "\r\n//\r\n");
            frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, "//frmFCSTreeVolumeEdit.LoadFVSOutTrees \r\n");
            frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, "//\r\n");
        }
        frmMain.g_oFrmMain.ActivateStandByAnimation(
            this.WindowState,
            this.Left,
            this.Height,
            this.Width,
            this.Top);
        frmMain.g_sbpInfo.Text = "Loading FVS Out Tree Table Data...Stand By";
            m_strSelectedDBFile = m_strTempDBFile;
            var strFvsTreeTable = this.cmbDatasource.Text; //e.g., FVS_CutTree

            using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(m_oDataMgr.GetConnectionString(m_strSelectedDBFile)))
            {
                conn.Open();
                // Attach FVSOUT_TREE_LIST.db to populate worktables
                m_oDataMgr.m_strSQL = $@"ATTACH DATABASE '{frmMain.g_oFrmMain.frmProject.uc_project1.m_strProjectDirectory.Trim()}{Tables.FVS.DefaultFVSTreeListDbFile}' AS TREES";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                // Attach master.db to populate worktables
                m_oDataMgr.m_strSQL = $@"ATTACH DATABASE '{m_oQueries.m_oDataSource.getFullPathAndFile(Datasource.TableTypes.Tree)}' AS MASTER";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                if (m_oDataMgr.TableExist(conn, Tables.VolumeAndBiomass.BiosumVolumesInputTable))
                    m_oDataMgr.SqlNonQuery(conn, "DROP TABLE " + Tables.VolumeAndBiomass.BiosumVolumesInputTable);
                frmMain.g_oTables.m_oFvs.CreateTvbcInputBiosumVolumesTable(m_oDataMgr, conn, Tables.VolumeAndBiomass.BiosumVolumesInputTable,true);
                m_oDataMgr.m_strSQL = Queries.VolumeAndBiomass.FVSOut.BuildInputTvbcTableForVolumeCalculation_Step1(
                                       Tables.VolumeAndBiomass.BiosumVolumesInputTable, strFvsTreeTable, strFvsVariant, strRxPackage);
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, m_oDataMgr.m_strSQL + "\r\n\r\n");
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                // FVS trees
                // Attach PREPOST_FVSOUT.db to populate worktables
                m_oDataMgr.m_strSQL = $@"ATTACH DATABASE '{frmMain.g_oFrmMain.frmProject.uc_project1.m_strProjectDirectory.Trim() + Tables.FVS.DefaultFVSOutDbFile}' AS FVSOUT";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, m_oDataMgr.m_strSQL + "\r\n\r\n");
                RxPackageItem_Collection oRxPackageItem_Collection = new RxPackageItem_Collection();
                RxTools oRxTools = new RxTools();
                RxPackageItem oRxItem = null;
                oRxTools.LoadAllRxPackageItemsFromTableIntoRxPackageCollection(m_oQueries, oRxPackageItem_Collection);
                for (int y = 0; y <= oRxPackageItem_Collection.Count - 1; y++)
                {
                    if (oRxPackageItem_Collection.Item(y).RxPackageId.Trim() == strRxPackage.Trim())
                    {
                        oRxItem = oRxPackageItem_Collection.Item(y);
                        break;
                    }
                        
                }

                var runTitle = $@"FVSOUT_{strFvsVariant}_P{strRxPackage}-{oRxItem.SimulationYear1Rx.Trim()}-{oRxItem.SimulationYear2Rx.Trim()}-{oRxItem.SimulationYear3Rx.Trim()}-{oRxItem.SimulationYear4Rx.Trim()}";
                m_oDataMgr.m_strSQL = Queries.VolumeAndBiomass.FVSOut.BuildInputSQLiteTableForVolumeCalculation_Step1a(Tables.VolumeAndBiomass.BiosumVolumesInputTable, runTitle);
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, m_oDataMgr.m_strSQL + "\r\n\r\n");
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                m_oDataMgr.m_strSQL = $@"DETACH 'FVSOUT'";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                // FIADB trees
                m_oDataMgr.m_strSQL = Queries.VolumeAndBiomass.FVSOut.BuildInputTableForTvbcVolumeCalculation_Step2(
                    Tables.VolumeAndBiomass.BiosumVolumesInputTable,
                    m_oQueries.m_oFIAPlot.m_strTreeTable, m_oQueries.m_oFIAPlot.m_strPlotTable,
                    m_oQueries.m_oFIAPlot.m_strCondTable);
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, m_oDataMgr.m_strSQL + "\r\n\r\n");
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                //Set DIAHTCD for FIADB Cycle<>1 trees to their Cycle=1 DIAHTCD values
                m_oDataMgr.m_strSQL = Queries.VolumeAndBiomass.FVSOut.BuildInputTableForVolumeCalculationDiaHtCdFiadb(m_oQueries.m_oFIAPlot.m_strTreeTable);
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                //Set DIAHTCD for FVS-Created trees using FIA_TREE_SPECIES_REF.WOODLAND_YN
                //Attach biosum_ref.db
                m_oDataMgr.m_strSQL = $@"attach '{m_oQueries.m_oDataSource.getFullPathAndFile(Datasource.TableTypes.FiaTreeSpeciesReference)}' as ref";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                m_oDataMgr.m_strSQL = Queries.VolumeAndBiomass.FVSOut.BuildInputTableForVolumeCalculationDiaHtCdFvs(Tables.ProcessorScenarioRun.DefaultFiaTreeSpeciesRefTableName);
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                // Set ECOSUBCD for FVS-Created trees
                m_oDataMgr.m_strSQL = Queries.VolumeAndBiomass.FVSOut.BuildInputTableForVolumeCalculationEcoSubCdFvs(m_oQueries.m_oFIAPlot.m_strPlotTable, m_oQueries.m_oFIAPlot.m_strCondTable);
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, m_oDataMgr.m_strSQL + "\r\n\r\n");

                // Overwrite ECOSUBCD for ALL trees, if needed, from ECOSUBCD_REF; biosum_ref.db was already attached above
                m_oDataMgr.m_strSQL = Queries.VolumeAndBiomass.FVSOut.BuildInputTableForVolumeCalculationEcoSubAll(Tables.VolumeAndBiomass.BiosumVolumesInputTable);
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, m_oDataMgr.m_strSQL + "\r\n\r\n");
                m_oDataMgr.m_strSQL = $@"DETACH ref";
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);

                m_oDataMgr.m_strSQL = Queries.VolumeAndBiomass.FVSOut.BuildInputTableForVolumeCalculation_Step3(
                    Tables.VolumeAndBiomass.BiosumVolumesInputTable, m_oQueries.m_oFIAPlot.m_strCondTable);
                if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 2)
                    frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile, m_oDataMgr.m_strSQL + "\r\n\r\n");
                m_oDataMgr.SqlNonQuery(conn, m_oDataMgr.m_strSQL);
            }

            m_strSelectedDBFile = m_strTempDBFile;
            uc_gridview1.LoadGridView(
            m_oDataMgr.GetConnectionString(m_strTempDBFile),            
             "SELECT * FROM " + Tables.VolumeAndBiomass.BiosumVolumesInputTable, this.cmbDatasource.Text.Trim());

        m_strGridTableSource = Tables.VolumeAndBiomass.BiosumVolumesInputTable;
        frmMain.g_oFrmMain.DeactivateStandByAnimation();
        frmMain.g_sbpInfo.Text = "Ready";

        if (frmMain.g_bDebug && frmMain.g_intDebugLevel > 1)
            frmMain.g_oUtils.WriteText(frmMain.g_oFrmMain.frmProject.uc_project1.m_strDebugFile,"---frmFCSTreeVolumeEdit.LoadFVSOutTrees \r\n");



    }
          private void LoadTreeSampleTvbc()
        {
            m_strSelectedDBFile = m_strTreeSampleDBFile;
            uc_gridview1.LoadGridView(m_oDataMgr.GetConnectionString(m_strTreeSampleDBFile),
            $@"SELECT * FROM {m_strSampleTvbcTable}", m_strSampleTvbcTable);
            m_strGridTableSource = m_strSampleTvbcTable;
        }

    private void btnEdit_Click(object sender, EventArgs e)
    {
            // Validate data grid
            if (uc_gridview1.m_dg.DataSource == null)
            {
                MessageBox.Show("Load the grid before editing a row!", "FIA Biosum");
                return;
            }
            
            //Collect all fields in current row to edit
        string gridValueOrNull(string value)
        {
            return !string.IsNullOrEmpty(value) ? value : "NULL";
        }
            selectedRow.Clear();
            selectedRow.Add(COL_ID, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ID].ToString().Trim()));
            if (m_strGridTableSource.Trim().Equals(Tables.Reference.DefaultTreeSampleTvbcTableName))
            {
                selectedRow.Add(COL_STATE, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STATE].ToString().Trim()));
                selectedRow.Add(COL_SPCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_SPCD].ToString().Trim()));
                selectedRow.Add(COL_DIA, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DIA].ToString().Trim()));
                selectedRow.Add(COL_HT, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_HT].ToString().Trim()));
                selectedRow.Add(COL_VOLLOCGRP, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_VOLLOCGRP].ToString().Trim()));
                selectedRow.Add(COL_ACTUALHT, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ACTUALHT].ToString().Trim()));
                selectedRow.Add(COL_STATUSCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STATUSCD].ToString().Trim()));
                selectedRow.Add(COL_TREECLCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_TREECLCD].ToString().Trim()));
                selectedRow.Add(COL_CR, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CR].ToString().Trim()));
                selectedRow.Add(COL_CULL, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULL].ToString().Trim()));
                selectedRow.Add(COL_ROUGHCULL, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ROUGHCULL].ToString().Trim()));
                selectedRow.Add(COL_DECAYCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DECAYCD].ToString().Trim()));
                selectedRow.Add(COL_WDLDSTEM, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_WDLDSTEM].ToString().Trim()));
                selectedRow.Add(COL_BALIVE, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_BALIVE].ToString().Trim()));
                selectedRow.Add(COL_UPPER_DIA, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_UPPER_DIA].ToString().Trim()));
                selectedRow.Add(COL_UPPER_DIA_HT, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_UPPER_DIA_HT].ToString().Trim()));
                selectedRow.Add(COL_CENTROID_DIA, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CENTROID_DIA].ToString().Trim()));
                selectedRow.Add(COL_CENTROID_DIA_HT_ACTUAL, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CENTROID_DIA_HT_ACTUAL].ToString().Trim()));
                selectedRow.Add(COL_HTDMP, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_HTDMP].ToString().Trim()));
                selectedRow.Add(COL_CULL_FLD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULL_FLD].ToString().Trim()));
                selectedRow.Add(COL_CULLFORM, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULLFORM].ToString().Trim()));
                selectedRow.Add(COL_CULLMSTOP, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULLMSTOP].ToString().Trim()));
                selectedRow.Add(COL_DIAHTCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DIAHTCD].ToString().Trim()));
                selectedRow.Add(COL_STANDING_DEAD_CD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STANDING_DEAD_CD].ToString().Trim()));
                selectedRow.Add(COL_ECOSUBCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ECOSUBCD].ToString().Trim()));
                selectedRow.Add(COL_STDORGCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STDORGCD].ToString().Trim()));

                //Update textboxes
                this.txtActualHt.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ACTUALHT].ToString().Trim());
                this.txtEcoSubCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ECOSUBCD].ToString().Trim());
                this.txtCR.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CR].ToString().Trim());
                this.txtCull.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULL].ToString().Trim());
                this.txtDbh.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DIA].ToString().Trim());
                this.txtHt.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_HT].ToString().Trim());
                this.txtDecayCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DECAYCD].ToString().Trim());
                this.txtCullFld.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULL_FLD].ToString().Trim());
                this.txtRoughCull.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ROUGHCULL].ToString().Trim());
                this.txtStateCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STATE].ToString().Trim());
                this.txtSpCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_SPCD].ToString().Trim());
                this.txtStatusCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STATUSCD].ToString().Trim());
                this.txtTreeClCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_TREECLCD].ToString().Trim());
                this.txtVolLocGrp.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_VOLLOCGRP].ToString().Trim());
                this.cboDiaHtCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DIAHTCD].ToString().Trim());
                this.cboStandingDead.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STANDING_DEAD_CD].ToString().Trim());
                string strStandingDead = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STANDING_DEAD_CD].ToString().Trim());
                if (strStandingDead.ToUpper().Equals("NULL"))
                {
                    this.cboStandingDead.Text = null;
                }
            }
            else
            {
                //FVS_CutTree columns are off by 2
                const int FVS_OFFSET = 2;
                selectedRow.Add(COL_STATE, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STATE - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_SPCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_SPCD - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_DIA, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DIA - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_HT, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_HT - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_VOLLOCGRP, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_VOLLOCGRP - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_ACTUALHT, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ACTUALHT - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_STATUSCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STATUSCD - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_TREECLCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_TREECLCD - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_CR, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CR - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_CULL, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULL - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_ROUGHCULL, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ROUGHCULL - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_DECAYCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DECAYCD - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_WDLDSTEM, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, 18].ToString().Trim()));
                selectedRow.Add(COL_BALIVE, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, 27].ToString().Trim()));
                selectedRow.Add(COL_UPPER_DIA, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_UPPER_DIA - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_UPPER_DIA_HT, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_UPPER_DIA_HT - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_CENTROID_DIA, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CENTROID_DIA - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_CENTROID_DIA_HT_ACTUAL, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CENTROID_DIA_HT_ACTUAL - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_HTDMP, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_HTDMP - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_CULL_FLD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULL_FLD - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_CULLFORM, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULLFORM - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_CULLMSTOP, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULLMSTOP - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_DIAHTCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DIAHTCD - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_STANDING_DEAD_CD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STANDING_DEAD_CD - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_ECOSUBCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ECOSUBCD - FVS_OFFSET].ToString().Trim()));
                selectedRow.Add(COL_STDORGCD, gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STDORGCD - FVS_OFFSET].ToString().Trim()));

                //Update textboxes
                this.txtActualHt.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ACTUALHT - FVS_OFFSET].ToString().Trim());
                this.txtEcoSubCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ECOSUBCD - FVS_OFFSET].ToString().Trim());
                this.txtCR.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CR - FVS_OFFSET].ToString().Trim());
                this.txtCull.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULL - FVS_OFFSET].ToString().Trim());
                this.txtDbh.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DIA - FVS_OFFSET].ToString().Trim());
                this.txtHt.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_HT - FVS_OFFSET].ToString().Trim());
                this.txtDecayCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DECAYCD - FVS_OFFSET].ToString().Trim());
                this.txtCullFld.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_CULL_FLD - FVS_OFFSET].ToString().Trim());
                this.txtRoughCull.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_ROUGHCULL - FVS_OFFSET].ToString().Trim());
                this.txtStateCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STATE - FVS_OFFSET].ToString().Trim());
                this.txtSpCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_SPCD - FVS_OFFSET].ToString().Trim());
                this.txtStatusCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STATUSCD - FVS_OFFSET].ToString().Trim());
                this.txtTreeClCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_TREECLCD - FVS_OFFSET].ToString().Trim());
                this.txtVolLocGrp.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_VOLLOCGRP - FVS_OFFSET].ToString().Trim());
                this.cboDiaHtCd.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_DIAHTCD - FVS_OFFSET].ToString().Trim());
                this.cboStandingDead.Text = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STANDING_DEAD_CD - FVS_OFFSET].ToString().Trim());
                string strStandingDead = gridValueOrNull(uc_gridview1.m_dg[uc_gridview1.m_intCurrRow - 1, COL_STANDING_DEAD_CD - FVS_OFFSET].ToString().Trim());
                if (strStandingDead.ToUpper().Equals("NULL"))
                {
                    this.cboStandingDead.Text = null;
                }
            }
            

        }

    private void frmFCSTreeVolumeEdit_Resize(object sender, EventArgs e)
    {
        ResizeForm();
    }
    private void ResizeForm()
    {
        //width
        groupBox2.Width = this.ClientSize.Width - (int)(groupBox2.Left * 2);
        groupBox1.Width = groupBox2.Width;
        btnCancel.Left = this.ClientSize.Width - btnCancel.Width - 5;

        progressBarBasic1.Width = btnCancel.Left - progressBarBasic1.Left - 3;
        lblPerc.Left = (int)(progressBarBasic1.Width / 2) - (int)(lblPerc.Width * .5);

        //top
        progressBarBasic1.Top = this.ClientSize.Height - progressBarBasic1.Height - 5;
        btnCancel.Top = progressBarBasic1.Top;
        groupBox2.Top = progressBarBasic1.Top - groupBox2.Height - 5;

        //height
        groupBox1.Height = groupBox2.Top - groupBox1.Top - 5;
        btnEdit.Top = groupBox1.Height - btnEdit.Height - 5;
        cmbDatasource.Top = btnEdit.Top;
        btnLoad.Top = btnEdit.Top;
        btnTreeVolBatch.Top = btnEdit.Top;
        btnLinkTableTest.Top = btnEdit.Top;
            btnExport.Top = btnEdit.Top;
        uc_gridview1.Height = cmbDatasource.Top - uc_gridview1.Top - 5;
        uc_gridview1.Width = groupBox1.Width - (uc_gridview1.Left * 2) - 5;

    }

    private void btnCancel_Click(object sender, EventArgs e)
    {
        frmMain.g_oDelegate.CurrentThreadProcessSuspended = true;
        frmMain.g_oDelegate.m_oThread.Suspend();
        bool bAbort = frmMain.g_oDelegate.AbortProcessing("FIA Biosum", "Cancel Running The Volume and Biosum Calculator (Y/N)?");
        if (bAbort)
        {
            
            if (frmMain.g_oDelegate.m_oThread.IsAlive)
            {
                frmMain.g_oDelegate.m_oThread.Join();
            }
            frmMain.g_oDelegate.StopThread();
            RunBatch_Finished();

            frmMain.g_oDelegate.m_oThread = null;

        }
        else frmMain.g_oDelegate.m_oThread.Resume();
    }

    private void frmFCSTreeVolumeEdit_FormClosing(object sender, FormClosingEventArgs e)
    {
        if (frmMain.g_oDelegate.CurrentThreadProcessStarted == true &&
            frmMain.g_oDelegate.CurrentThreadProcessDone == false)
        {
            btnCancel_Click(null, null);
            if (frmMain.g_oDelegate.CurrentThreadProcessAborted == true)
            {
            }
            else
            {
                e.Cancel = true; return;
            }

            

        }
        this.Dispose();
    }

    private void btnLinkTableTest_Click(object sender, EventArgs e)
    {

        frmMain.g_oDelegate.InitializeThreadEvents();
        frmMain.g_oDelegate.m_oEventStopThread.Reset();
        frmMain.g_oDelegate.m_oEventThreadStopped.Reset();
        frmMain.g_oDelegate.m_oThread = new Thread(new ThreadStart(this.TestExternalDatabaseConnection));
        frmMain.g_oDelegate.m_oThread.IsBackground = true;
        frmMain.g_oDelegate.m_oThread.Start();

    
    }
    private void TestExternalDatabaseConnection()
    {
        frmMain.g_oDelegate.CurrentThreadProcessDone = false;
        string str="";

        bool tvbcTreeDbExists = System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\" + Tables.VolumeAndBiomass.DefaultTvbcWorkDatabase);
        bool tvbcJarExists = System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\FIA_TreeVBC.jar");
        bool tvbcTreeCalcBatExists = System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_tree_calc.bat");
        bool tvbcJarExecuted = false;

            //RUN here
            SQLite.ADO.DataMgr dataMgr = new SQLite.ADO.DataMgr();
            if (tvbcTreeDbExists && tvbcJarExists && tvbcTreeCalcBatExists)
            {
                // vacuum tvbc database before running test
                try
                {
                    string strDbVacuumDbPath = frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\" + Tables.VolumeAndBiomass.DefaultTvbcWorkDatabase;
                    using (System.Data.SQLite.SQLiteConnection conn = new System.Data.SQLite.SQLiteConnection(dataMgr.GetConnectionString(strDbVacuumDbPath)))
                    {
                        conn.Open();
                        System.Data.SQLite.SQLiteCommand command = conn.CreateCommand();
                        command.CommandText = $@"DELETE FROM {Tables.VolumeAndBiomass.TvbcTreeDataTable}";
                        command.ExecuteNonQuery();
                        command.CommandText = $@"DELETE FROM {Tables.VolumeAndBiomass.TvbcTreeDataCalcTable}";
                        command.ExecuteNonQuery();
                        command.CommandText = "VACUUM";
                        command.ExecuteNonQuery();
                    }
                }
                catch (Exception e)
                {
                    MessageBox.Show("An error occurred when trying to vacuum the database!", "FIA BioSum");
                    m_intError = -1;
                }

                frmMain.g_oUtils.RunProcess(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum", "tvbc_tree_calc.bat N", "BAT", false);
                tvbcJarExecuted = true;
            }
            else
            {
                m_intError = -1;
                m_strError = "Missing required files";
            }

            bool TvbcErrorMsgExists = System.IO.File.Exists(frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_error_msg.txt");
            if (TvbcErrorMsgExists)
            {
                if (!string.IsNullOrEmpty(m_strError))
                {
                    if (m_strError.IndexOf("JAVA.EXE", 0) > 0)
                        m_strError = "Problem detected running JAVA.EXE. Check log at " + frmMain.g_oEnv.strApplicationDataDirectory + "\\FIABiosum\\tvbc_error_msg.txt";
                    m_intError = -2;
                }
            }

            str = $@"tvbc_tree_data.db & FIA_TreeVBC.jar test report
                {Environment.NewLine}-----------------------------------------
                {Environment.NewLine}Table Name: tvbc_tree_data_calc
                {Environment.NewLine}tvbc_tree_data.DB FOUND: {(tvbcTreeDbExists ? "Yes" : "No")}
                {Environment.NewLine}TVBC_TREE_CALC.BAT FOUND: {(tvbcTreeCalcBatExists ? "Yes" : "No")}
                {Environment.NewLine}FIA_TreeVBC.jar FOUND: {(tvbcJarExists ? "Yes" : "No")}
                {Environment.NewLine}FIA_TreeVBC EXECUTED:{(tvbcJarExecuted ? "Yes" : "No")}
                {Environment.NewLine}Tvbc_Errors FOUND: {(TvbcErrorMsgExists ? "Yes" : "No")}";

            if (m_intError != 0)
                str += $"{Environment.NewLine}Error Message: {m_strError}";

            MessageBox.Show(str, "FIA Biosum");

        frmMain.g_oFrmMain.DeactivateStandByAnimation();
        frmMain.g_oDelegate.CurrentThreadProcessDone = true;
        frmMain.g_oDelegate.m_oEventThreadStopped.Set();
        this.Invoke(frmMain.g_oDelegate.m_oDelegateThreadFinished);
    }

    private void txtStateCd_TextChanged(object sender, EventArgs e)
    {

    }

    private void label17_Click(object sender, EventArgs e)
    {

    }
  }
}
