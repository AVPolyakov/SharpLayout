using System;
using System.IO;
using PdfSharp.Drawing;

namespace SharpLayout
{
    public interface IGraphics
    {
        void DrawImage(Func<Stream> imageContent, double x, double y);
        void DrawImage(Func<Stream> imageContent, double x, double y, Func<double, double> width, Func<double, double> height);
        void DrawString(string s, Font font, XBrush brush, double x, double y);
        void DrawLine(XPen pen, double x1, double y1, double x2, double y2);
        void DrawRectangle(XBrush brush, double x, double y, double width, double height);
        double MeasureStringWidth(string text, Font font, XStringFormat stringFormat);
        void DrawLines(XPen pen, XPoint[] points);
    }
}