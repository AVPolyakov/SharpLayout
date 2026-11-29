using System.Collections.Concurrent;
using PdfSharp.Drawing;
using SharpLayout.NativePdf;

namespace SharpLayout
{
    public class Font
    {
        private static readonly ConcurrentDictionary<FontKey, XFont> cache = new();

        private static XFont GetXFont(FontFamilyInfo familyInfo, double emSize, XFontStyle style, XPdfFontOptions pdfOptions, out  FontKey key)
        {
            key = new FontKey(familyInfo.Name, emSize, style, pdfOptions.FontEncoding);
            if (cache.TryGetValue(key, out var value))
                return value;
            var xFont = new XFont(familyInfo.Name, emSize, style, pdfOptions);
            cache.TryAdd(key, xFont);
            return xFont;
        }

        public FontKey Key { get; }

        public Font(FontFamilyInfo familyInfo, double size, XFontStyle style, XPdfFontOptions pdfOptions)
        {
            FamilyInfo = familyInfo;
            Size = size;
            Style = style;
            XFont = GetXFont(familyInfo, size, style, pdfOptions, out  var key);
            Key = key;
            Metrics = FontStorage.GetMetrics(this);
        }

        internal TrueTypeMetrics Metrics { get; }

        public FontFamilyInfo FamilyInfo { get; }

        private XFont XFont { get; }

        public double GetHeight() => Metrics.GetHeight(Size);

        public bool Underline => XFont.Underline;
        
        public bool Strikeout => XFont.Strikeout;

        public double Size { get; }
        
        public XFontStyle Style { get; }
        
        public XPdfFontOptions PdfOptions => XFont.PdfOptions;

        public bool Bold => XFont.Bold;
        
        public bool Italic => XFont.Italic;

        public string Name => XFont.Name;
    }
}