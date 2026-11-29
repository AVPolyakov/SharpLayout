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

        public Font(FontFamilyInfo familyInfo, double emSize, XFontStyle style, XPdfFontOptions pdfOptions)
        {
            FamilyInfo = familyInfo;
            XFont = GetXFont(familyInfo, emSize, style, pdfOptions, out  var key);
            Key = key;
            Metrics = FontStorage.GetMetrics(this);
        }

        internal TrueTypeMetrics Metrics;

        public FontFamilyInfo FamilyInfo { get; }
        
        public XFont XFont { get; }

        public double GetHeight() => XFont.GetHeight();

        public bool Underline => XFont.Underline;
        
        public bool Strikeout => XFont.Strikeout;

        public double Size => XFont.Size;

        public XFontStyle Style => XFont.Style;

        public XPdfFontOptions PdfOptions => XFont.PdfOptions;

        public bool Bold => XFont.Bold;
        
        public bool Italic => XFont.Italic;

        public string Name => XFont.Name;
    }
}