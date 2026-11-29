using SharpLayout.Fonts;

namespace SharpLayout
{
    public static class DefaultFontFamilies
    {
        public static FontFamilyInfo Roboto => slot.FamilyInfo("Roboto");
        
        private static readonly FontSlot slot = new();
        
        static DefaultFontFamilies() => slot.Install(typeof(FontAnchor));
    }
}