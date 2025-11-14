using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Office = Microsoft.Office.Core;
using Microsoft.Office.Interop.PowerPoint;
using System.Diagnostics;

namespace PPTPlusPlus
{
    [Flags] public enum Position
    {
        None = 0,
        North = 1,
        West = 2,
        East = 4,
        South = 8,
        Center = 16,
        NorthWest = North | West,
        NorthEast = North | East,
        SouthWest = South | West,
        SouthEast = South | East,
        NorthCenter = North | Center,
        WestCenter = West | Center,
        EastCenter = East | Center,
        SouthCenter = South | Center,
    }

    public static class PositionExtensions
    {
        public static bool IsCardinal(this Position position)
        {
            return (
                position == Position.North
                || position == Position.West
                || position == Position.East
                || position == Position.South
            );
        }
    }

    public partial class ThisAddIn
    {
        private Position anchor = Position.None;
        private float? anchorLeft;
        private float? anchorTop;
        private float? clipboardWidth;
        private float? clipboardHeight;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        public void Anchor(Position position)
        {
            if (position == Position.Center)
            {
                if ((anchor & Position.Center) != 0)
                {
                    anchor &= ~Position.Center;
                }
                else if (anchor.IsCardinal())
                {
                    anchor |= Position.Center;
                }
                else
                {
                    anchor = Position.Center;
                }
            }
            else if (position.IsCardinal() && (anchor == Position.Center || anchor == (position & Position.Center)))
            {
                anchor ^= position;
            }
            else if (anchor != position)
            {
                anchor = position;
            }
            else
            {
                anchor = Position.None;
            }

            if (Application.ActiveWindow.Selection.Type != PpSelectionType.ppSelectionShapes)
            {
                anchor = Position.None;
            }

            updateAnchor();
            updateRibbon();
        }

        public void Move(Position position)
        {
            var selection = Application.ActiveWindow.Selection;
            if (selection.Type != PpSelectionType.ppSelectionShapes)
            {
                return;
            }

            if (anchor == Position.None)
            {
                anchor = position;
                updateAnchor();
            }

            foreach (Shape shape in selection.ShapeRange)
            {
                if (anchorLeft is float left)
                {
                    left -= ((position & Position.West) != 0)
                        ? 0.0f
                        : ((position & Position.East) != 0)
                        ? shape.Width
                        : (shape.Width / 2);
                    shape.Left = left;
                }
                if (anchorTop is float top)
                {
                    top -= ((position & Position.North) != 0)
                        ? 0.0f
                        : ((position & Position.South) != 0)
                        ? shape.Height
                        : (shape.Height / 2);
                    shape.Top = top;
                }
            }

            anchor = Position.None;
            updateAnchor();
            updateRibbon();
        }

        public void CreateFrame()
        {
            var selection = Application.ActiveWindow.Selection;
            if (selection.Type != PpSelectionType.ppSelectionShapes)
            {
                return;
            }

            var xMin = float.PositiveInfinity;
            var xMax = float.NegativeInfinity;
            var yMin = float.PositiveInfinity;
            var yMax = float.NegativeInfinity;
            foreach (Shape shape in selection.ShapeRange)
            {
                xMin = Math.Min(xMin, shape.Left);
                xMax = Math.Max(xMax, shape.Left + shape.Width);
                yMin = Math.Min(yMin, shape.Top);
                yMax = Math.Max(yMax, shape.Top + shape.Height);
            }
            var width = xMax - xMin;
            var height = yMax - yMin;

            Slide slide = Application.ActiveWindow.View.Slide;
            Shape frame = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, xMin, yMin, width, height);
            frame.Fill.Visible = Office.MsoTriState.msoFalse;
            frame.Line.Weight = 3f;
            frame.Line.ForeColor.RGB = 0;
            frame.Line.DashStyle = Office.MsoLineDashStyle.msoLineDash;
            frame.Select();
        }

        public void DuplicateInPlace()
        {
            var selection = Application.ActiveWindow.Selection;
            if (selection.Type != PpSelectionType.ppSelectionShapes)
            {
                return;
            }

            ShapeRange duplicates = selection.ShapeRange.Duplicate();
            for (int i = 1; i <= duplicates.Count; i++)
            {
                Shape original = selection.ShapeRange[i];
                Shape duplicate = duplicates[i];
                duplicate.Left = original.Left;
                duplicate.Top = original.Top;
            }
            duplicates.Select();
        }

        public void HideNotSelected()
        {
            var selection = Application.ActiveWindow.Selection;
            var shapes = new HashSet<Shape>();
            if (selection.Type == PpSelectionType.ppSelectionShapes)
            {
                foreach (Shape shape in selection.ShapeRange)
                {
                    shapes.Add(shape);
                }
            }

            Slide slide = Application.ActiveWindow.View.Slide;
            foreach (Shape shape in slide.Shapes)
            {
                if (!shapes.Contains(shape))
                {
                    shape.Visible = Office.MsoTriState.msoFalse;
                }
            }
        }

        private void updateAnchor()
        {
            var selection = Application.ActiveWindow.Selection;

            if ((anchor & Position.West) != 0)
            {
                var x = float.PositiveInfinity;
                foreach (Shape shape in selection.ShapeRange)
                {
                    x = Math.Min(x, shape.Left);
                }
                anchorLeft = x;
            }
            else if ((anchor & Position.East) != 0)
            {
                var x = float.NegativeInfinity;
                foreach (Shape shape in selection.ShapeRange)
                {
                    x = Math.Max(x, shape.Left + shape.Width);
                }
                anchorLeft = x;
            }
            else if ((anchor & Position.Center) != 0)
            {
                var xMin = float.PositiveInfinity;
                var xMax = float.NegativeInfinity;
                foreach (Shape shape in selection.ShapeRange)
                {
                    xMin = Math.Min(xMin, shape.Left);
                    xMax = Math.Max(xMax, shape.Left + shape.Width);
                }
                anchorLeft = (xMin + xMax) / 2f;
            }
            else
            {
                anchorLeft = null;
            }

            if ((anchor & Position.North) != 0)
            {
                var y = float.PositiveInfinity;
                foreach (Shape shape in selection.ShapeRange)
                {
                    y = Math.Min(y, shape.Top);
                }
                anchorTop = y;
            }
            else if ((anchor & Position.South) != 0)
            {
                var y = float.NegativeInfinity;
                foreach (Shape shape in selection.ShapeRange)
                {
                    y = Math.Max(y, shape.Top + shape.Height);
                }
                anchorTop = y;
            }
            else if ((anchor & Position.Center) != 0)
            {
                var yMin = float.PositiveInfinity;
                var yMax = float.NegativeInfinity;
                foreach (Shape shape in selection.ShapeRange)
                {
                    yMin = Math.Min(yMin, shape.Top);
                    yMax = Math.Max(yMax, shape.Top + shape.Height);
                }
                anchorTop = (yMin + yMax) / 2f;
            }
            else
            {
                anchorTop = null;
            }
        }

        public void CopySize()
        {
            var selection = Application.ActiveWindow.Selection;
            if (selection.Type != PpSelectionType.ppSelectionShapes)
            {
                return;
            }

            var xMin = float.PositiveInfinity;
            var xMax = float.NegativeInfinity;
            var yMin = float.PositiveInfinity;
            var yMax = float.NegativeInfinity;
            foreach (Shape shape in selection.ShapeRange)
            {
                xMin = Math.Min(xMin, shape.Left);
                xMax = Math.Max(xMax, shape.Left + shape.Width);
                yMin = Math.Min(yMin, shape.Top);
                yMax = Math.Max(yMax, shape.Top + shape.Height);
            }

            clipboardWidth = xMax - xMin;
            clipboardHeight = yMax - yMin;
        }

        public void PasteWidth()
        {
            var selection = Application.ActiveWindow.Selection;
            if (selection.Type != PpSelectionType.ppSelectionShapes)
            {
                return;
            }

            if (clipboardWidth is float width)
            {
                foreach (Shape shape in selection.ShapeRange)
                {
                    shape.Width = width;
                }
            }
        }

        public void PasteHeight()
        {
            var selection = Application.ActiveWindow.Selection;
            if (selection.Type != PpSelectionType.ppSelectionShapes)
            {
                return;
            }

            if (clipboardHeight is float height)
            {
                foreach (Shape shape in selection.ShapeRange)
                {
                    shape.Height = height;
                }
            }
        }

        private void updateRibbon()
        {
            Globals.Ribbons.Ribbon.btnAnchorNw.Checked = anchor == Position.NorthWest;
            Globals.Ribbons.Ribbon.btnAnchorN.Checked = anchor == Position.North || anchor == Position.NorthCenter;
            Globals.Ribbons.Ribbon.btnAnchorNe.Checked = anchor == Position.NorthEast;
            Globals.Ribbons.Ribbon.btnAnchorW.Checked = anchor == Position.West || anchor == Position.WestCenter;
            Globals.Ribbons.Ribbon.btnAnchorCenter.Checked = (anchor & Position.Center) != 0;
            Globals.Ribbons.Ribbon.btnAnchorE.Checked = anchor == Position.East || anchor == Position.EastCenter;
            Globals.Ribbons.Ribbon.btnAnchorSw.Checked = anchor == Position.SouthWest;
            Globals.Ribbons.Ribbon.btnAnchorS.Checked = anchor == Position.South || anchor == Position.SouthCenter;
            Globals.Ribbons.Ribbon.btnAnchorSe.Checked = anchor == Position.SouthEast;
        }

        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
