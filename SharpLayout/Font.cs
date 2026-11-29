using System;
using PdfSharp.Drawing;
using SharpLayout.NativePdf;

namespace SharpLayout
{
    public class Font
    {
        public Font(FontFamilyInfo familyInfo, double size, XFontStyle style, XPdfFontOptions pdfOptions)
        {
            FamilyInfo = familyInfo;
            Size = size;
            Style = style;
            Metrics = FontStorage.GetMetrics(this);
        }

        internal TrueTypeMetrics Metrics { get; }

        public FontFamilyInfo FamilyInfo { get; }

        private XFont XFont => throw new NotImplementedException();

        public double GetHeight() => Metrics.GetHeight(Size);

        public bool Underline => XFont.Underline;
        
        public bool Strikeout => XFont.Strikeout;

        public double Size { get; }
        
        public XFontStyle Style { get; }
        
        public XPdfFontOptions PdfOptions => throw new NotImplementedException();

        public bool Bold => XFont.Bold;
        
        public bool Italic => XFont.Italic;

        public string Name => XFont.Name;
    }
}