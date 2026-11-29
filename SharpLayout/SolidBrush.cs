using PdfSharp.Drawing;

namespace SharpLayout
{
    public class SolidBrush : Brush
    {
        public XColor Color { get; }

        public SolidBrush(XColor color)
        {
            Color = color;
        }
    }
}