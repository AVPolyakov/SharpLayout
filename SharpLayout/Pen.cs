using PdfSharp.Drawing;

namespace SharpLayout
{
    public class Pen
    {
        public XColor Color { get; set; }
        public double Width { get; set; }
        public DashStyle DashStyle { get; set; }
        
        private double[] _dashPattern;
        public double[] DashPattern
        {
            get => _dashPattern;
            set
            {
                _dashPattern = value;
                DashStyle = DashStyle.Custom;
            }
        }

        public Pen(XColor color, double width)
        {
            Color = color;
            Width = width;
            DashStyle = DashStyle.Solid;
        }
    }
}