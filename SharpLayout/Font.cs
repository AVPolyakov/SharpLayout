using PdfSharp.Drawing;
using SharpLayout.NativePdf;

namespace SharpLayout
{
    public class Font
    {
        public Font(FontFamilyInfo familyInfo, double size, FontStyle style)
        {
            FamilyInfo = familyInfo;
            Size = size;
            Style = style;
            Metrics = familyInfo.Slot.GetMetrics(
                familyInfo.Name,
                isBold: style.HasFlag(FontStyle.Bold),
                isItalic: style.HasFlag(FontStyle.Italic));
        }

        internal TrueTypeMetrics Metrics { get; }

        public FontFamilyInfo FamilyInfo { get; }

        public double GetHeight() => Metrics.GetHeight(Size);

        public bool Underline => Style.HasFlag(FontStyle.Underline);
        
        public bool Strikeout => Style.HasFlag(FontStyle.Strikeout);

        public double Size { get; }
        
        public FontStyle Style { get; }
        
        public bool Bold => Style.HasFlag(FontStyle.Bold);
        
        public bool Italic => Style.HasFlag(FontStyle.Italic);

        public string Name => FamilyInfo.Name;
    }
}