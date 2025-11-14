namespace PPTPlusPlus
{
    partial class Ribbon : Microsoft.Office.Tools.Ribbon.RibbonBase
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        public Ribbon()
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
            this.tabPosition = this.Factory.CreateRibbonTab();
            this.groupAnchor = this.Factory.CreateRibbonGroup();
            this.box1 = this.Factory.CreateRibbonBox();
            this.box2 = this.Factory.CreateRibbonBox();
            this.btnAnchorNw = this.Factory.CreateRibbonToggleButton();
            this.btnAnchorW = this.Factory.CreateRibbonToggleButton();
            this.btnAnchorSw = this.Factory.CreateRibbonToggleButton();
            this.box3 = this.Factory.CreateRibbonBox();
            this.btnAnchorN = this.Factory.CreateRibbonToggleButton();
            this.btnAnchorCenter = this.Factory.CreateRibbonToggleButton();
            this.btnAnchorS = this.Factory.CreateRibbonToggleButton();
            this.box4 = this.Factory.CreateRibbonBox();
            this.btnAnchorNe = this.Factory.CreateRibbonToggleButton();
            this.btnAnchorE = this.Factory.CreateRibbonToggleButton();
            this.btnAnchorSe = this.Factory.CreateRibbonToggleButton();
            this.group1 = this.Factory.CreateRibbonGroup();
            this.box5 = this.Factory.CreateRibbonBox();
            this.box6 = this.Factory.CreateRibbonBox();
            this.btnMoveNw = this.Factory.CreateRibbonButton();
            this.btnMoveW = this.Factory.CreateRibbonButton();
            this.btnMoveSw = this.Factory.CreateRibbonButton();
            this.box7 = this.Factory.CreateRibbonBox();
            this.btnMoveN = this.Factory.CreateRibbonButton();
            this.btnMoveCenter = this.Factory.CreateRibbonButton();
            this.btnMoveS = this.Factory.CreateRibbonButton();
            this.box8 = this.Factory.CreateRibbonBox();
            this.btnMoveNe = this.Factory.CreateRibbonButton();
            this.btnMoveE = this.Factory.CreateRibbonButton();
            this.btnMoveSe = this.Factory.CreateRibbonButton();
            this.group2 = this.Factory.CreateRibbonGroup();
            this.btnFrameSelection = this.Factory.CreateRibbonButton();
            this.btnDuplicateInPlace = this.Factory.CreateRibbonButton();
            this.btnHideNotSelected = this.Factory.CreateRibbonButton();
            this.group3 = this.Factory.CreateRibbonGroup();
            this.btnCopySize = this.Factory.CreateRibbonButton();
            this.btnPasteWidth = this.Factory.CreateRibbonButton();
            this.btnPasteHeigth = this.Factory.CreateRibbonButton();
            this.tabPosition.SuspendLayout();
            this.groupAnchor.SuspendLayout();
            this.box1.SuspendLayout();
            this.box2.SuspendLayout();
            this.box3.SuspendLayout();
            this.box4.SuspendLayout();
            this.group1.SuspendLayout();
            this.box5.SuspendLayout();
            this.box6.SuspendLayout();
            this.box7.SuspendLayout();
            this.box8.SuspendLayout();
            this.group2.SuspendLayout();
            this.group3.SuspendLayout();
            this.SuspendLayout();
            // 
            // tabPosition
            // 
            this.tabPosition.Groups.Add(this.groupAnchor);
            this.tabPosition.Groups.Add(this.group1);
            this.tabPosition.Groups.Add(this.group3);
            this.tabPosition.Groups.Add(this.group2);
            this.tabPosition.Label = "Position";
            this.tabPosition.Name = "tabPosition";
            this.tabPosition.Position = this.Factory.RibbonPosition.BeforeOfficeId("TabTransitions");
            // 
            // groupAnchor
            // 
            this.groupAnchor.Items.Add(this.box1);
            this.groupAnchor.Label = "Anchor";
            this.groupAnchor.Name = "groupAnchor";
            // 
            // box1
            // 
            this.box1.Items.Add(this.box2);
            this.box1.Items.Add(this.box3);
            this.box1.Items.Add(this.box4);
            this.box1.Name = "box1";
            // 
            // box2
            // 
            this.box2.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.box2.Items.Add(this.btnAnchorNw);
            this.box2.Items.Add(this.btnAnchorW);
            this.box2.Items.Add(this.btnAnchorSw);
            this.box2.Name = "box2";
            // 
            // btnAnchorNw
            // 
            this.btnAnchorNw.Label = "↖";
            this.btnAnchorNw.Name = "btnAnchorNw";
            this.btnAnchorNw.ScreenTip = "Anchor top left";
            this.btnAnchorNw.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAnchorNw_Click);
            // 
            // btnAnchorW
            // 
            this.btnAnchorW.Label = "│";
            this.btnAnchorW.Name = "btnAnchorW";
            this.btnAnchorW.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAnchorW_Click);
            // 
            // btnAnchorSw
            // 
            this.btnAnchorSw.Label = "↙";
            this.btnAnchorSw.Name = "btnAnchorSw";
            this.btnAnchorSw.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAnchorSw_Click);
            // 
            // box3
            // 
            this.box3.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.box3.Items.Add(this.btnAnchorN);
            this.box3.Items.Add(this.btnAnchorCenter);
            this.box3.Items.Add(this.btnAnchorS);
            this.box3.Name = "box3";
            // 
            // btnAnchorN
            // 
            this.btnAnchorN.Label = "─";
            this.btnAnchorN.Name = "btnAnchorN";
            this.btnAnchorN.ScreenTip = "Anchor top";
            this.btnAnchorN.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAnchorN_Click);
            // 
            // btnAnchorCenter
            // 
            this.btnAnchorCenter.Label = " • ";
            this.btnAnchorCenter.Name = "btnAnchorCenter";
            this.btnAnchorCenter.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAnchorCenter_Click);
            // 
            // btnAnchorS
            // 
            this.btnAnchorS.Label = "─";
            this.btnAnchorS.Name = "btnAnchorS";
            this.btnAnchorS.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAnchorS_Click);
            // 
            // box4
            // 
            this.box4.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.box4.Items.Add(this.btnAnchorNe);
            this.box4.Items.Add(this.btnAnchorE);
            this.box4.Items.Add(this.btnAnchorSe);
            this.box4.Name = "box4";
            // 
            // btnAnchorNe
            // 
            this.btnAnchorNe.Label = "↗";
            this.btnAnchorNe.Name = "btnAnchorNe";
            this.btnAnchorNe.ScreenTip = "Anchor top right";
            this.btnAnchorNe.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAnchorNe_Click);
            // 
            // btnAnchorE
            // 
            this.btnAnchorE.Label = "│";
            this.btnAnchorE.Name = "btnAnchorE";
            this.btnAnchorE.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAnchorE_Click);
            // 
            // btnAnchorSe
            // 
            this.btnAnchorSe.Label = "↘";
            this.btnAnchorSe.Name = "btnAnchorSe";
            this.btnAnchorSe.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnAnchorSe_Click);
            // 
            // group1
            // 
            this.group1.Items.Add(this.box5);
            this.group1.Label = "Move";
            this.group1.Name = "group1";
            // 
            // box5
            // 
            this.box5.Items.Add(this.box6);
            this.box5.Items.Add(this.box7);
            this.box5.Items.Add(this.box8);
            this.box5.Name = "box5";
            // 
            // box6
            // 
            this.box6.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.box6.Items.Add(this.btnMoveNw);
            this.box6.Items.Add(this.btnMoveW);
            this.box6.Items.Add(this.btnMoveSw);
            this.box6.Name = "box6";
            // 
            // btnMoveNw
            // 
            this.btnMoveNw.Label = "↖";
            this.btnMoveNw.Name = "btnMoveNw";
            this.btnMoveNw.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnMoveNw_Click);
            // 
            // btnMoveW
            // 
            this.btnMoveW.Label = "│";
            this.btnMoveW.Name = "btnMoveW";
            this.btnMoveW.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnMoveW_Click);
            // 
            // btnMoveSw
            // 
            this.btnMoveSw.Label = "↙";
            this.btnMoveSw.Name = "btnMoveSw";
            this.btnMoveSw.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnMoveSw_Click);
            // 
            // box7
            // 
            this.box7.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.box7.Items.Add(this.btnMoveN);
            this.box7.Items.Add(this.btnMoveCenter);
            this.box7.Items.Add(this.btnMoveS);
            this.box7.Name = "box7";
            // 
            // btnMoveN
            // 
            this.btnMoveN.Label = "─";
            this.btnMoveN.Name = "btnMoveN";
            this.btnMoveN.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnMoveN_Click);
            // 
            // btnMoveCenter
            // 
            this.btnMoveCenter.Label = " • ";
            this.btnMoveCenter.Name = "btnMoveCenter";
            this.btnMoveCenter.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnMoveCenter_Click);
            // 
            // btnMoveS
            // 
            this.btnMoveS.Label = "─";
            this.btnMoveS.Name = "btnMoveS";
            this.btnMoveS.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnMoveS_Click);
            // 
            // box8
            // 
            this.box8.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
            this.box8.Items.Add(this.btnMoveNe);
            this.box8.Items.Add(this.btnMoveE);
            this.box8.Items.Add(this.btnMoveSe);
            this.box8.Name = "box8";
            // 
            // btnMoveNe
            // 
            this.btnMoveNe.Label = "↗";
            this.btnMoveNe.Name = "btnMoveNe";
            this.btnMoveNe.ScreenTip = "Anchor top right";
            this.btnMoveNe.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnMoveNe_Click);
            // 
            // btnMoveE
            // 
            this.btnMoveE.Label = "│";
            this.btnMoveE.Name = "btnMoveE";
            this.btnMoveE.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnMoveE_Click);
            // 
            // btnMoveSe
            // 
            this.btnMoveSe.Label = "↘";
            this.btnMoveSe.Name = "btnMoveSe";
            this.btnMoveSe.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnMoveSe_Click);
            // 
            // group2
            // 
            this.group2.Items.Add(this.btnFrameSelection);
            this.group2.Items.Add(this.btnDuplicateInPlace);
            this.group2.Items.Add(this.btnHideNotSelected);
            this.group2.Label = "Objects";
            this.group2.Name = "group2";
            // 
            // btnFrameSelection
            // 
            this.btnFrameSelection.Label = "Frame Selection";
            this.btnFrameSelection.Name = "btnFrameSelection";
            this.btnFrameSelection.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnFrameSelection_Click);
            // 
            // btnDuplicateInPlace
            // 
            this.btnDuplicateInPlace.Label = "Duplicate In Place";
            this.btnDuplicateInPlace.Name = "btnDuplicateInPlace";
            this.btnDuplicateInPlace.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnDuplicateInPlace_Click);
            // 
            // btnHideNotSelected
            // 
            this.btnHideNotSelected.Label = "Hide Not Selected";
            this.btnHideNotSelected.Name = "btnHideNotSelected";
            this.btnHideNotSelected.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnHideNotSelected_Click);
            // 
            // group3
            // 
            this.group3.Items.Add(this.btnCopySize);
            this.group3.Items.Add(this.btnPasteWidth);
            this.group3.Items.Add(this.btnPasteHeigth);
            this.group3.Label = "Size";
            this.group3.Name = "group3";
            // 
            // btnCopySize
            // 
            this.btnCopySize.Label = "Copy Size";
            this.btnCopySize.Name = "btnCopySize";
            this.btnCopySize.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnCopySize_Click);
            // 
            // btnPasteWidth
            // 
            this.btnPasteWidth.Label = "Paste Width";
            this.btnPasteWidth.Name = "btnPasteWidth";
            this.btnPasteWidth.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPasteWidth_Click);
            // 
            // btnPasteHeigth
            // 
            this.btnPasteHeigth.Label = "Paste Height";
            this.btnPasteHeigth.Name = "btnPasteHeigth";
            this.btnPasteHeigth.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.btnPasteHeigth_Click);
            // 
            // Ribbon
            // 
            this.Name = "Ribbon";
            this.RibbonType = "Microsoft.PowerPoint.Presentation";
            this.Tabs.Add(this.tabPosition);
            this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.Ribbon_Load);
            this.tabPosition.ResumeLayout(false);
            this.tabPosition.PerformLayout();
            this.groupAnchor.ResumeLayout(false);
            this.groupAnchor.PerformLayout();
            this.box1.ResumeLayout(false);
            this.box1.PerformLayout();
            this.box2.ResumeLayout(false);
            this.box2.PerformLayout();
            this.box3.ResumeLayout(false);
            this.box3.PerformLayout();
            this.box4.ResumeLayout(false);
            this.box4.PerformLayout();
            this.group1.ResumeLayout(false);
            this.group1.PerformLayout();
            this.box5.ResumeLayout(false);
            this.box5.PerformLayout();
            this.box6.ResumeLayout(false);
            this.box6.PerformLayout();
            this.box7.ResumeLayout(false);
            this.box7.PerformLayout();
            this.box8.ResumeLayout(false);
            this.box8.PerformLayout();
            this.group2.ResumeLayout(false);
            this.group2.PerformLayout();
            this.group3.ResumeLayout(false);
            this.group3.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        internal Microsoft.Office.Tools.Ribbon.RibbonTab tabPosition;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup groupAnchor;
        internal Microsoft.Office.Tools.Ribbon.RibbonToggleButton btnAnchorNw;
        internal Microsoft.Office.Tools.Ribbon.RibbonToggleButton btnAnchorN;
        internal Microsoft.Office.Tools.Ribbon.RibbonToggleButton btnAnchorNe;
        internal Microsoft.Office.Tools.Ribbon.RibbonToggleButton btnAnchorW;
        internal Microsoft.Office.Tools.Ribbon.RibbonToggleButton btnAnchorCenter;
        internal Microsoft.Office.Tools.Ribbon.RibbonToggleButton btnAnchorE;
        internal Microsoft.Office.Tools.Ribbon.RibbonToggleButton btnAnchorSw;
        internal Microsoft.Office.Tools.Ribbon.RibbonToggleButton btnAnchorS;
        internal Microsoft.Office.Tools.Ribbon.RibbonToggleButton btnAnchorSe;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox box1;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox box2;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox box3;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox box4;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group1;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox box5;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox box6;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox box7;
        internal Microsoft.Office.Tools.Ribbon.RibbonBox box8;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnMoveNe;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnMoveE;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnMoveSe;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnMoveNw;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnMoveW;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnMoveSw;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnMoveN;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnMoveCenter;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnMoveS;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group2;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnFrameSelection;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnDuplicateInPlace;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnHideNotSelected;
        internal Microsoft.Office.Tools.Ribbon.RibbonGroup group3;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnCopySize;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnPasteWidth;
        internal Microsoft.Office.Tools.Ribbon.RibbonButton btnPasteHeigth;
    }

    partial class ThisRibbonCollection
    {
        internal Ribbon Ribbon
        {
            get { return this.GetRibbon<Ribbon>(); }
        }
    }
}
