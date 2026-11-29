namespace SharpLayout
{
    public class FontFamilyInfo
    {
        public FontSlot Slot { get; }
        public string Name { get; }

        internal FontFamilyInfo(FontSlot slot, string name)
        {
            Slot = slot;
            Name = name;
        }
    }
}