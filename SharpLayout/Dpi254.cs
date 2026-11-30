using static SharpLayout.Util;

namespace SharpLayout
{
    public static class Dpi254
    {
        public static double Px(double value) => Cm(value / 100d);
    }
}