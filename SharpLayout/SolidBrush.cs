using PdfSharp.Drawing;

namespace SharpLayout
{
    public class SolidBrush : Brush
    {
        public Color Color { get; }

        public SolidBrush(Color color)
        {
            Color = color;
        }
    }
}