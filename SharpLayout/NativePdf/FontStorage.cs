using System.Collections.Concurrent;
using PdfSharp.Drawing;

namespace SharpLayout.NativePdf;

internal static class FontStorage
{
    private static readonly ConcurrentDictionary<FontResolutionKey, TrueTypeMetrics> _trueTypeMetricsDictionary = new();

    public static TrueTypeMetrics GetMetrics(Font font)
    {
        var key = new FontResolutionKey(font.FamilyInfo.Name,
            isBold: font.Style.HasFlag(XFontStyle.Bold), isItalic: font.Style.HasFlag(XFontStyle.Italic));

        return _trueTypeMetricsDictionary.GetOrAdd(
            key,
            _ => font.FamilyInfo.Slot.GetMetrics(
                font.FamilyInfo.Name,
                isBold: font.Style.HasFlag(XFontStyle.Bold), 
                isItalic: font.Style.HasFlag(XFontStyle.Italic)));
    }
}