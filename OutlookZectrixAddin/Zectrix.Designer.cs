namespace OutlookZectrixAddin
{
    partial class Zectrix : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public Zectrix()
            : base(Globals.Factory.GetRibbonFactory())
        {
            InitializeComponent();
        }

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

        #region Component Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            this.tab1 = this.Factory.CreateRibbonTab();
            this.group1 = this.Factory.CreateRibbonGroup();
            this.sync = this.Factory.CreateRibbonButton();
            this.apiKey = this.Factory.CreateRibbonEditBox();
            this.deviceId = this.Factory.CreateRibbonEditBox();
            this.syncTimer = new System.Windows.Forms.Timer(this.components);
            this.tab1.SuspendLayout();
            this.group1.SuspendLayout();
            this.SuspendLayout();
            // 
            // tab1
            // 
            this.tab1.ControlId.ControlIdType = Microsoft.Office.Tools.Ribbon.RibbonControlIdType.Office;
            this.tab1.Groups.Add(this.group1);
            this.tab1.Label = "Zectrix";
            this.tab1.Name = "tab1";
            // 
            // group1
            // 
            this.group1.Items.Add(this.sync);
            this.group1.Items.Add(this.apiKey);
            this.group1.Items.Add(this.deviceId);
            this.group1.Label = "Settings";
            this.group1.Name = "group1";
            // 
            // sync
            // 
            this.sync.Label = "Sync";
            this.sync.Name = "sync";
            this.sync.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.sync_Click);
            // 
            // apiKey
            // 
            this.apiKey.Label = "APIKey";
            this.apiKey.MaxLength = 100;
            this.apiKey.Name = "apiKey";
            this.apiKey.Text = null;
            this.apiKey.TextChanged += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.apiKey_TextChanged);
            // 
            // deviceId
            // 
            this.deviceId.Label = "DeviceID";
            this.deviceId.MaxLength = 100;
            this.deviceId.Name = "deviceId";
            this.deviceId.Text = null;
            this.deviceId.TextChanged += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.deviceId_TextChanged);
            // 
            // syncTimer
            // 
            this.syncTimer.Enabled = true;
            this.syncTimer.Interval = 600000;
            this.syncTimer.Tick += new System.EventHandler(this.syncTimer_Tick);
            // 
            // Zectrix
            // 
            this.Name = "Zectrix";
            this.RibbonType = "Microsoft.Outlook.Explorer";
            this.Tabs.Add(this.tab1);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.Ribbon1_Load);
            this.tab1.ResumeLayout(false);
            this.tab1.PerformLayout();
            this.group1.ResumeLayout(false);
            this.group1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tab1;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton sync;
        internal Microsoft.Office.Tools.Ribbon.RibbonEditBox deviceId;
        internal Microsoft.Office.Tools.Ribbon.RibbonEditBox apiKey;
        private System.Windows.Forms.Timer syncTimer;
    }

    partial class ThisRibbonCollection
    {
        internal Zectrix Ribbon1
        {
            get { return this.GetRibbon<Zectrix>(); }
        }
    }
}
