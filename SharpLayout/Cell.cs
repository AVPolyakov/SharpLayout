using System;
using System.Collections.Generic;
using System.Linq;
using PdfSharp.Drawing;
using static SharpLayout.Direction;

namespace SharpLayout
{
    public class Cell
    {
        public Table Table { get; }

        public int RowIndex { get; }
        
        public int ColumnIndex { get; }

        public double ColumnWidth => Table.Columns[ColumnIndex].Width;

        private int? rowspan;
        public int? Rowspan() => rowspan;
        public Cell Rowspan(int? value)
        {
            rowspan = value;
            return this;
        }

        private int? colspan;
        public int? Colspan() => colspan;
        public Cell Colspan(int? value)
        {
            colspan = value;
            return this;
        }

        private Option<Pen> leftBorder;
        public Option<Pen> LeftBorder() => leftBorder;
        public Cell LeftBorder(Option<Pen> value)
        {
            leftBorder = value;
            return this;
        }

        private Option<Pen> rightBorder;
        public Option<Pen> RightBorder() => rightBorder;
        public Cell RightBorder(Option<Pen> value)
        {
            rightBorder = value;
            return this;
        }

        private Option<Pen> topBorder;
        public Option<Pen> TopBorder() => topBorder;
        public Cell TopBorder(Option<Pen> value)
        {
            topBorder = value;
            return this;
        }

        private Option<Pen> bottomBorder;
        public Option<Pen> BottomBorder() => bottomBorder;
        public Cell BottomBorder(Option<Pen> value)
        {
            bottomBorder = value;
            return this;
        }

        public Cell Border(Direction direction, Pen value)
        {
            if (direction.HasFlag(Left)) LeftBorder(value);
            if (direction.HasFlag(Right)) RightBorder(value);
            if (direction.HasFlag(Top)) TopBorder(value);
            if (direction.HasFlag(Bottom)) BottomBorder(value);
            return this;
        }

        public Cell Border(Direction direction, double value) => Border(direction, new Pen(XColors.Black, value));

        private XColor? backgroundColor;
        public XColor? BackgroundColor() => backgroundColor;
        public Cell BackgroundColor(XColor? value)
        {
            backgroundColor = value;
            return this;
        }

        public readonly List<IElement> Elements = new List<IElement>();

        public IEnumerable<Paragraph> Paragraphs => Elements
            .Where(_ => _.Match(p => true, t => false, image => false))
            .Select(_ => _.Match(p => p, t => throw new Exception(), image => throw new Exception()));

        public Cell Add(IElement value)
        {
            Elements.Add(value);
            return this;
        }

        private VerticalAlign? verticalAlign;
        public VerticalAlign? VerticalAlign() => verticalAlign;
        public Cell VerticalAlign(VerticalAlign? value)
        {
            verticalAlign = value;
            return this;
        }

        private List<CallerInfo> callerInfos;
        public List<CallerInfo> CallerInfos
        {
            get
            {
                if (Document.CollectCallerInfo && callerInfos == null)
                    callerInfos = new List<CallerInfo>();
                return callerInfos;
            }
        }

        internal Cell(Table table, int rowIndex, int columnIndex)
        {
            Table = table;
            ColumnIndex = columnIndex;
            RowIndex = rowIndex;
        }
    }
}