using Microsoft.Office.Interop.PowerPoint;
using Microsoft.Office.Tools.Ribbon;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace PPTPlusPlus
{
    public partial class Ribbon
    {
        private void Ribbon_Load(object sender, RibbonUIEventArgs e)
        {

        }

        private void btnAnchorNw_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Anchor(Position.NorthWest);
        }
        private void btnAnchorN_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Anchor(Position.North);
        }
        private void btnAnchorNe_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Anchor(Position.NorthEast);
        }
        private void btnAnchorW_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Anchor(Position.West);
        }
        private void btnAnchorCenter_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Anchor(Position.Center);
        }
        private void btnAnchorE_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Anchor(Position.East);
        }
        private void btnAnchorSw_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Anchor(Position.SouthWest);
        }
        private void btnAnchorS_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Anchor(Position.South);
        }
        private void btnAnchorSe_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Anchor(Position.SouthEast);
        }
        private void btnMoveNw_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Move(Position.NorthWest);
        }
        private void btnMoveN_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Move(Position.North);
        }
        private void btnMoveNe_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Move(Position.NorthEast);
        }
        private void btnMoveW_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Move(Position.West);
        }
        private void btnMoveCenter_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Move(Position.Center);
        }
        private void btnMoveE_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Move(Position.East);
        }
        private void btnMoveSw_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Move(Position.SouthWest);
        }
        private void btnMoveS_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Move(Position.South);
        }
        private void btnMoveSe_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.Move(Position.SouthEast);
        }
        private void btnFrameSelection_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.CreateFrame();
        }
        private void btnDuplicateInPlace_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.DuplicateInPlace();
        }
        private void btnHideNotSelected_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.HideNotSelected();
        }
        private void btnCopySize_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.CopySize();
        }
        private void btnPasteWidth_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.PasteWidth();
        }
        private void btnPasteHeigth_Click(object sender, RibbonControlEventArgs e)
        {
            Globals.ThisAddIn.PasteHeight();
        }
    }
}
