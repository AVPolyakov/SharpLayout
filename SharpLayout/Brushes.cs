using PdfSharp.Drawing;

namespace SharpLayout
{
    public static class Brushes
    {
        public static SolidBrush Black { get; } = new SolidBrush(XColors.Black);
        public static SolidBrush White { get; } = new SolidBrush(XColors.White);
        public static SolidBrush Red { get; } = new SolidBrush(XColors.Red);
        public static SolidBrush Green { get; } = new SolidBrush(XColors.Green);
        public static SolidBrush Blue { get; } = new SolidBrush(XColors.Blue);
        public static SolidBrush Yellow { get; } = new SolidBrush(XColors.Yellow);
        public static SolidBrush Gray { get; } = new SolidBrush(XColors.Gray);
        public static SolidBrush LightGray { get; } = new SolidBrush(XColors.LightGray);
        public static SolidBrush DarkGray { get; } = new SolidBrush(XColors.DarkGray);
        public static SolidBrush Transparent { get; } = new SolidBrush(XColors.Transparent);
    }
}