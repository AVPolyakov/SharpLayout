using System;
using PdfSharp.Drawing;

namespace SharpLayout
{
    public struct FontKey : IEquatable<FontKey>
    {
        public string Name { get; }
        public double Size { get; }
        public XFontStyle Style { get; }

        public FontKey(string name, double size, XFontStyle style)
        {
            Name = name;
            Size = size;
            Style = style;
        }

        public bool Equals(FontKey other)
        {
            return string.Equals(Name, other.Name) && Size.Equals(other.Size) && Style == other.Style;
        }

        public override bool Equals(object obj)
        {
            if (ReferenceEquals(null, obj)) return false;
            return obj is FontKey other && Equals(other);
        }

        public override int GetHashCode()
        {
            unchecked
            {
                var hashCode = Name != null ? Name.GetHashCode() : 0;
                hashCode = hashCode * 397 ^ Size.GetHashCode();
                hashCode = hashCode * 397 ^ (int) Style;
                return hashCode;
            }
        }
    }
}