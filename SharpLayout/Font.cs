using PdfSharp.Drawing;
using SharpLayout.NativePdf;

namespace SharpLayout
{
    public class Font
    {
        public Font(FontFamilyInfo familyInfo, double size, XFontStyle style)
        {
            FamilyInfo = familyInfo;
            Size = size;
            Style = style;
            Metrics = familyInfo.Slot.GetMetrics(
                familyInfo.Name,
                isBold: style.HasFlag(XFontStyle.Bold),
                isItalic: style.HasFlag(XFontStyle.Italic));
        }

        internal TrueTypeMetrics Metrics { get; }

        public FontFamilyInfo FamilyInfo { get; }

        public double GetHeight() => Metrics.GetHeight(Size);

        public bool Underline => Style.HasFlag(XFontStyle.Underline);
        
        public bool Strikeout => Style.HasFlag(XFontStyle.Strikeout);

        public double Size { get; }
        
        public XFontStyle Style { get; }
        
        public bool Bold => Style.HasFlag(XFontStyle.Bold);
        
        public bool Italic => Style.HasFlag(XFontStyle.Italic);

        public string Name => FamilyInfo.Name;
    }
}