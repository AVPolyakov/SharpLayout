using System;
using static SharpLayout.Util;

namespace SharpLayout
{
    public class PageSettings
    {
        public double PageWidth
        {
            get
            {
                switch (Orientation)
                {
                    case PageOrientation.Portrait:
                        return Mm(210);
                    case PageOrientation.Landscape:
                        return Mm(297);
                    default:
                        throw new ArgumentOutOfRangeException();
                }
            }
        }

        public double PageHeight
        {
            get
            {
                switch (Orientation)
                {
                    case PageOrientation.Portrait:
                        return Mm(297);
                    case PageOrientation.Landscape:
                        return Mm(210);
                    default:
                        throw new ArgumentOutOfRangeException();
                }
            }
        }

        public double LeftMargin { get; set; } = Cm(1);
        
        public double RightMargin { get; set; } = Cm(1);
        
        public double TopMargin { get; set; } = Cm(1);
        
        public double BottomMargin { get; set; } = Cm(1);

        public PageOrientation Orientation { get; set; } = PageOrientation.Portrait;

        public double PageWidthWithoutMargins => PageWidth - LeftMargin - RightMargin;
    }
}